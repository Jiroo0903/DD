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
    # 当 component_splitter 工具运行时不弹窗
    suppress_flag = File.join(ENV['TEMP'] || '.', 'component_splitter', 'suppress_ui')
    unless File.exist?(suppress_flag)
      UI.messagebox(msg)
    end
    log("UI suppressed") if File.exist?(suppress_flag)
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

  # ── 非 ArcCurve 曲线弧线拟合 ──
  # 对焊接多段线 / 导入几何中的曲线段，检查顶点是否共圆，
  # 若共圆则返回圆心、半径、法向量及起止角，否则返回 nil
  def self.fit_arc_from_curve(curve, t)
    verts = curve.vertices
    return nil if verts.length < 3

    pts = verts.map { |v| v.position.transform(t) }
    n_pts = pts.length

    # 首/中/尾三点确定圆
    a = pts[0]
    b = pts[n_pts / 2]
    c = pts[n_pts - 1]

    ab_vec = b - a
    ac_vec = c - a
    cross_vec = ab_vec.cross(ac_vec)
    return nil if cross_vec.length < 0.001   # 三点共线

    normal_vec = cross_vec.normalize

    # 在三点所在平面上构建局部 2D 坐标系
    u_axis = ab_vec.normalize
    v_axis = normal_vec.cross(u_axis).normalize

    # 将所有顶点映射到该平面
    origin = a
    pts_2d = pts.map do |pt|
      d_vec = pt - origin
      [d_vec.dot(u_axis), d_vec.dot(v_axis)]
    end

    # 三点法求圆中心 (2D)
    ax, ay = pts_2d[0]
    bx, by = pts_2d[n_pts / 2]
    cx, cy = pts_2d[n_pts - 1]

    d_abx = bx - ax; d_aby = by - ay
    d_acx = cx - ax; d_acy = cy - ay

    det = 2.0 * (d_abx * d_acy - d_aby * d_acx)
    return nil if det.abs < 0.0001

    ab_l2 = d_abx * d_abx + d_aby * d_aby
    ac_l2 = d_acx * d_acx + d_acy * d_acy

    cx_2d = ax + (d_acy * ab_l2 - d_aby * ac_l2) / det
    cy_2d = ay + (d_abx * ac_l2 - d_acx * ab_l2) / det

    # 圆心 (3D)
    center_3d = Geom::Point3d.new(
      origin.x + cx_2d * u_axis.x + cy_2d * v_axis.x,
      origin.y + cx_2d * u_axis.y + cy_2d * v_axis.y,
      origin.z + cx_2d * u_axis.z + cy_2d * v_axis.z
    )

    radius = center_3d.distance(a)
    return nil if radius < 0.001

    # 验证所有顶点在圆上（公差 ≈ 0.5 mm）
    tol = 0.5.mm
    pts.each do |pt|
      return nil if (pt.distance(center_3d) - radius).abs > tol
    end

    # 起止角度
    v_first = a - center_3d
    v_last  = c - center_3d

    sa = Math.atan2(v_first.dot(v_axis), v_first.dot(u_axis))
    ea = Math.atan2(v_last.dot(v_axis),  v_last.dot(u_axis))

    # EA > SA
    ea += 2.0 * Math::PI while ea < sa

    arc_data = {
      center:       [center_3d.x.to_f, center_3d.y.to_f, center_3d.z.to_f],
      radius:       radius.to_f,
      normal:       [normal_vec.x.to_f, normal_vec.y.to_f, normal_vec.z.to_f],
      start_angle:  sa,
      end_angle:    ea
    }

    if ea - sa >= Math::PI * 1.999
      [:circle, arc_data]
    else
      [:arc, arc_data]
    end
  end

  def self.collect_entity(entity, t, name)
    geo = @data[name] ||= { edges: [], faces: [], circles: [], arcs: [] }

    case entity
    when Sketchup::Edge
      curve = entity.curve
      if curve
        cid = curve.object_id
        unless @curve_ids[cid]
          @curve_ids[cid] = true
          if curve.is_a?(Sketchup::ArcCurve)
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
          else
            # 非 ArcCurve 曲线（焊接多段线/导入几何等）→ 尝试拟合为圆弧
            result = fit_arc_from_curve(curve, t)
            if result
              kind, arc_data = result
              if kind == :circle
                geo[:circles] << arc_data
              else
                geo[:arcs] << arc_data
              end
            else
              # 拟合失败，以线段形式导出每条边
              curve.edges.each do |e|
                s = e.start.position.transform(t)
                ep = e.end.position.transform(t)
                geo[:edges] << [s.x.to_f, s.y.to_f, s.z.to_f, ep.x.to_f, ep.y.to_f, ep.z.to_f]
              end
            end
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
