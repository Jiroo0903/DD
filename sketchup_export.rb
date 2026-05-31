# encoding: UTF-8
# SketchUp 2024 Plugin: CAD Component Export v4
# 自动导出模型几何数据为 JSON，支持组件级别分离

module CADExport
  LOG = File.join(ENV['TEMP'] || '.', 'sketchup_cad_export.log')

  def self.log(msg)
    File.open(LOG, 'a') { |f| f.puts("[#{Time.now}] #{msg}") }
  rescue; end

  def self.check_and_export
    model = Sketchup.active_model
    return unless model
    path = model.path.to_s
    return if path.empty? || @exported == path
    @exported = path
    log("Model: #{path}")
    @curve_ids = {}
    export(model)
  rescue => ex
    log("Error: #{ex.message}\n#{ex.backtrace.first(5).join("\n")}")
  end

  def self.export(model)
    # 数据结构: 每个组件单独收集
    @data = {}
    identity = Geom::Transformation.new

    model.entities.each do |e|
      case e
      when Sketchup::Group
        name = e.name.to_s.empty? ? "Group_#{e.entityID}" : e.name
        begin
          t2 = identity * e.transformation
          comp_geom(name, e.entities, t2)
        rescue => ex
          log("Group #{name}: #{ex.message}")
        end
      when Sketchup::ComponentInstance
        name = e.definition.name.to_s.empty? ? "Comp_#{e.entityID}" : e.definition.name
        begin
          t2 = identity * e.transformation
          comp_geom(name, e.definition.entities, t2)
        rescue => ex
          log("Comp #{name}: #{ex.message}")
        end
      else
        # 未分组实体收集到 __root__
        collect_entity(e, identity, "__root__")
      end
    end

    # 转换 mm
    k = 25.4
    result = {}
    @data.each do |name, geo|
      result[name] = {
        'edges' => geo[:edges].map { |e| e.map { |v| (v * k).round(3) } },
        'faces' => geo[:faces].map { |l| l.map { |v| v.map { |c| (c * k).round(3) } } },
        'circles' => geo[:circles].map do |c|
          { 'center' => c[:center].map { |v| (v * k).round(3) },
            'radius' => (c[:radius] * k).round(3),
            'normal' => c[:normal].map { |v| v.round(4) } }
        end,
        'arcs' => geo[:arcs].map do |a|
          { 'center' => a[:center].map { |v| (v * k).round(3) },
            'radius' => (a[:radius] * k).round(3),
            'normal' => a[:normal].map { |v| v.round(4) },
            'start_angle' => a[:start_angle].round(4),
            'end_angle' => a[:end_angle].round(4) }
        end
      }
    end

    counts = result.map { |n, g| "#{n}: e#{g['edges'].length} f#{g['faces'].length} c#{g['circles'].length}" }
    log("Components: #{counts.join(' | ')}")

    out = File.join(File.dirname(model.path),
      "#{File.basename(model.path, '.skp')}_cad_export.json")
    require 'json'
    File.write(out, JSON.pretty_generate({ 'unit' => 'mm', 'components' => result }))
    log("Saved: #{out} (#{File.size(out)} bytes)")

    msg = "#{result.length} parts exported:\n#{counts.join("\n")}\n-> #{File.basename(out)}"
    UI.messagebox(msg)
  rescue => ex
    log("Export err: #{ex.message}\n#{ex.backtrace.first(5).join("\n")}")
  end

  def self.comp_geom(name, entities, t)
    @data[name] ||= { edges: [], faces: [], circles: [], arcs: [] }
    old = @current
    @current = name
    entities.each { |e| collect_entity(e, t, name) }
    @current = old
  end

  def self.collect_entity(entity, t, name)
    geo = @data[name] ||= { edges: [], faces: [], circles: [], arcs: [] }

    case entity
    when Sketchup::Edge
      curve = entity.curve
      if curve && curve.is_a?(Sketchup::ArcCurve)
        cid = curve.object_id
        unless @curve_ids[cid]
          @curve_ids[cid] = true
          center = curve.center.transform(t)
          normal = curve.normal.transform(t)
          if curve.end_angle - curve.start_angle >= Math::PI * 1.999
            geo[:circles] << {
              center: [center.x.to_f, center.y.to_f, center.z.to_f],
              radius: curve.radius.to_f,
              normal: [normal.x.to_f, normal.y.to_f, normal.z.to_f]
            }
          else
            geo[:arcs] << {
              center: [center.x.to_f, center.y.to_f, center.z.to_f],
              radius: curve.radius.to_f,
              normal: [normal.x.to_f, normal.y.to_f, normal.z.to_f],
              start_angle: curve.start_angle.to_f,
              end_angle: curve.end_angle.to_f
            }
          end
        end
      else
        s = entity.start.position.transform(t)
        e = entity.end.position.transform(t)
        geo[:edges] << [s.x.to_f, s.y.to_f, s.z.to_f, e.x.to_f, e.y.to_f, e.z.to_f]
      end

    when Sketchup::Face
      pts = entity.outer_loop.vertices.map { |v|
        p = v.position.transform(t)
        [p.x.to_f, p.y.to_f, p.z.to_f]
      }
      geo[:faces] << pts if pts.length >= 3

    when Sketchup::Group
      name2 = entity.name.to_s.empty? ? "#{name}/G_#{entity.entityID}" : "#{name}/#{entity.name}"
      t2 = t * entity.transformation
      comp_geom(name2, entity.entities, t2)

    when Sketchup::ComponentInstance
      name2 = entity.definition.name.to_s.empty? ? "#{name}/C_#{entity.entityID}" : "#{name}/#{entity.definition.name}"
      t2 = t * entity.transformation
      comp_geom(name2, entity.definition.entities, t2)
    end
  end

  log("Plugin v4 (component-aware) loaded, starting timer...")
  UI.start_timer(1.0, true) { check_and_export }
  log("Timer started")
end
