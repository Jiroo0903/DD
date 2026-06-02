# encoding: UTF-8
# SketchUp Plugin: Component Splitter & Axis Standardizer v1.0
#
# 与 Python GUI 配合工作:
# 1. Python 将 job.json 写入 %TEMP%/component_splitter/
# 2. 本插件检测到 job.json 后自动开始处理
# 3. 处理过程中实时更新 status.json
# 4. 完成后自动清理并退出 SketchUp
#
# 功能:
#   - 提取模型中所有顶级组件和群组
#   - 轴向标准化: 最长边→X轴, 中边→Y轴, 最短边→Z轴
#   - 每个组件导出为独立 .skp 文件

require 'json'
require 'fileutils'

module ComponentSplitter
  JOB_DIR = File.join(ENV['TEMP'] || '.', 'component_splitter')
  JOB_FILE = File.join(JOB_DIR, 'job.json')
  STATUS_FILE = File.join(JOB_DIR, 'status.json')
  LOG_FILE = File.join(JOB_DIR, 'plugin.log')

  @state = :idle          # :idle | :standardizing | :exporting | :completed | :error
  @job = nil
  @entities = []          # [{name:, type:, status:}]
  @current_index = 0
  @output_dir = nil
  @working_copy = nil
  @export_busy = false    # 防止 timer 重复触发导出
  @results = { 'success' => 0, 'failed' => 0 }

  # ── 日志 ──────────────────────────────────────────────
  def self.log(msg)
    Dir.mkdir(JOB_DIR) unless Dir.exist?(JOB_DIR)
    File.open(LOG_FILE, 'a') { |f| f.puts("[#{Time.now.strftime('%H:%M:%S')}] #{msg}") }
  rescue
  end

  # ── 状态写入 ──────────────────────────────────────────
  def self.write_status(status, message, current = nil, total = nil)
    Dir.mkdir(JOB_DIR) unless Dir.exist?(JOB_DIR)
    data = {
      'status' => status,
      'message' => message,
      'progress' => (current && total) ? { 'current' => current, 'total' => total } : nil,
      'components' => @entities.map { |e| { 'name' => e[:name], 'type' => e[:type], 'status' => e[:status] } },
      'results' => @results,
      'error' => nil
    }
    File.write(STATUS_FILE, JSON.pretty_generate(data))
  rescue => ex
    log("Status write error: #{ex.message}")
  end

  # ── 任务检测 ──────────────────────────────────────────
  def self.detect_job
    return unless File.exist?(JOB_FILE)
    model = Sketchup.active_model
    return unless model && !model.path.empty?

    begin
      job = JSON.parse(File.read(JOB_FILE, encoding: 'UTF-8'))
    rescue
      return
    end

    expected = File.expand_path(job['input']).tr('\\', '/')
    current  = File.expand_path(model.path).tr('\\', '/')

    if expected == current
      log("任务匹配: #{job['input']}")
      @job = job
      @output_dir = job['output_dir']
      FileUtils.mkdir_p(@output_dir)
      start_processing
    end
  rescue => ex
    log("检测失败: #{ex.message}\n#{ex.backtrace.first(5).join("\n")}")
  end

  # ── 主处理入口 ────────────────────────────────────────
  def self.start_processing
    @state = :standardizing
    @entities = []
    @results = { 'success' => 0, 'failed' => 0 }
    model = Sketchup.active_model

    write_status('running', '正在扫描模型中的组件…')

    # 收集所有顶级组件和群组
    name_counts = Hash.new(0)
    raw_list = []

    model.entities.each do |e|
      case e
      when Sketchup::ComponentInstance
        name = e.definition.name.to_s.strip
        name = "组件_#{e.entityID}" if name.empty?
        raw_list << { name: name, entityID: e.entityID, type: 'Component', entity: e }
        name_counts[name] += 1
      when Sketchup::Group
        name = e.name.to_s.strip
        name = "群组_#{e.entityID}" if name.empty?
        raw_list << { name: name, entityID: e.entityID, type: 'Group', entity: e }
        name_counts[name] += 1
      end
    end

    if raw_list.empty?
      write_status('completed', '模型中没有顶级组件或群组，无需处理')
      @state = :completed
      UI.start_timer(1.0, false) { Sketchup.active_model.close(false) }
      return
    end

    # 处理重名
    counters = Hash.new(0)
    raw_list.each do |item|
      if name_counts[item[:name]] > 1
        counters[item[:name]] += 1
        item[:display_name] = "#{item[:name]}_#{counters[item[:name]]}"
      else
        item[:display_name] = item[:name]
      end
    end

    @entities = raw_list
    log("发现 #{@entities.length} 个实体: #{@entities.map { |e| e[:display_name] }.join(', ')}")

    standardize_all
  rescue => ex
    log("处理失败: #{ex.message}\n#{ex.backtrace.first(5).join("\n")}")
    write_status('error', "处理失败: #{ex.message}")
    @state = :error
  end

  # ── 批量标准化 ────────────────────────────────────────
  def self.standardize_all
    model = Sketchup.active_model
    total = @entities.length

    @entities.each_with_index do |info, idx|
      write_status('running', "标准化轴向: #{info[:display_name]}", idx + 1, total)

      entity = info[:entity]
      # 预先设置 lookup_name（即使标准化失败也能导出原始组件）
      if entity && entity.valid?
        if entity.is_a?(Sketchup::ComponentInstance)
          def_name = entity.definition.name.to_s.strip
          info[:lookup_name] = def_name.empty? ? info[:display_name] : def_name
        else
          gname = entity.name.to_s.strip
          info[:lookup_name] = gname.empty? ? info[:display_name] : gname
        end
      else
        info[:lookup_name] = info[:display_name]
      end

      next unless entity && entity.valid?

      begin
        standardize_entity(entity, info[:display_name])
        info[:status] = 'standardized'
        # 标准化后名字可能变了（make_unique 会给定义新名字）
        if entity.is_a?(Sketchup::ComponentInstance)
          info[:lookup_name] = entity.definition.name
        else
          if entity.name.to_s.empty?
            entity.name = info[:display_name]
          end
          info[:lookup_name] = entity.name
        end
        log("已标准化: #{info[:display_name]} → def=#{info[:lookup_name]}")
      rescue => ex
        log("标准化失败 #{info[:display_name]}: #{ex.message}")
        info[:status] = 'standardized'  # 不标记为 error，继续导出未标准化的版本
        # lookup_name 已在上方设置
      end
    end

    # 保存工作副本
    @working_copy = File.join(JOB_DIR, "working_#{Time.now.strftime('%Y%m%d_%H%M%S')}.skp")
    model.save(@working_copy)
    log("工作副本: #{@working_copy}")

    # 进入导出阶段 — 直接导出第一个组件（已在工作副本中）
    @state = :exporting
    @current_index = 0
    @export_busy = false
    @expecting_reload = false
    write_status('running', "开始逐个导出 #{@entities.length} 个组件", 0, @entities.length)
    UI.start_timer(0.5, false) { export_current_component }
  end

  # ── 轴向标准化 ────────────────────────────────────────
  def self.standardize_entity(entity, label = '')
    definition = nil
    if entity.is_a?(Sketchup::ComponentInstance)
      begin
        entity.make_unique
      rescue
        # 某些组件可能无法 make_unique，跳过
      end
      definition = entity.definition
    else
      definition = entity.definition
    end
    return unless definition

    standardize_definition_axes(definition, label)
  end

  def self.standardize_definition_axes(definition, label = '')
    bounds = definition.bounds
    w = bounds.width.to_f
    d = bounds.depth.to_f
    h = bounds.height.to_f

    return if w < 0.01 || d < 0.01 || h < 0.01

    # 确定轴向映射: 最长边→X, 第二长→Z, 最短→Y
    dims = { x: w, y: d, z: h }
    sorted = dims.sort_by { |_, v| -v }
    long_axis  = sorted[0][0]
    mid_axis   = sorted[1][0]
    short_axis = ({ x: 1, y: 1, z: 1 }.keys - [long_axis, mid_axis])[0]

    log("  [#{label}] bounds: X=#{w.round(1)} Y=#{d.round(1)} Z=#{h.round(1)} → long=#{long_axis}(#{sorted[0][1].round(1)}) mid=#{mid_axis}(#{sorted[1][1].round(1)}) short=#{short_axis}(#{sorted[2][1].round(1)})")

    return if long_axis == :x && mid_axis == :z  # 已经是标准方向

    origin = Geom::Point3d.new(0, 0, 0)
    x_axis = Geom::Vector3d.new(1, 0, 0)
    y_axis = Geom::Vector3d.new(0, 1, 0)
    z_axis = Geom::Vector3d.new(0, 0, 1)

    # 目标: 最长→X, 最短→Y, 第二长→Z
    rotation = case [long_axis, mid_axis]
    when [:x, :y]  # X→X, Y→Z, Z→Y
      log("  [#{label}] case [:x,:y] rotate +90° around X")
      Geom::Transformation.rotation(origin, x_axis, 90.degrees)
    when [:y, :x]  # Y→X, X→Z, Z→Y
      log("  [#{label}] case [:y,:x] rotate +120° around (1,1,1)")
      Geom::Transformation.rotation(origin, Geom::Vector3d.new(1,1,1), 120.degrees)
    when [:y, :z]  # Y→X, Z→Z, X→Y; 实际效果绕Y轴
      log("  [#{label}] case [:y,:z] rotate -90° around Y")
      Geom::Transformation.rotation(origin, y_axis, -90.degrees)
    when [:z, :x]  # Z→X, X→Z, Y→Y; 实际效果绕Z轴
      log("  [#{label}] case [:z,:x] rotate -90° around Z")
      Geom::Transformation.rotation(origin, z_axis, -90.degrees)
    when [:z, :y]  # Z→X, Y→Z, X→Y
      log("  [#{label}] case [:z,:y] rotate -120° around (1,1,1)")
      Geom::Transformation.rotation(origin, Geom::Vector3d.new(1,1,1), -120.degrees)
    end

    ctr = bounds.center
    to_origin = Geom::Transformation.translation(origin - ctr)
    back      = Geom::Transformation.translation(ctr - origin)
    full_tr = to_origin * rotation * back

    entities_arr = definition.entities.to_a
    definition.entities.transform_entities(full_tr, entities_arr) unless entities_arr.empty?

    nb = definition.bounds
    log("  [#{label}] 标准化后 bounds: X=#{nb.width.to_f.round(1)} Y=#{nb.depth.to_f.round(1)} Z=#{nb.height.to_f.round(1)}")
  rescue => ex
    log("  Axes error [#{label}]: #{ex.message}")
  end

  # ── 导出循环 ──────────────────────────────────────────
  def self.open_working_copy
    @expecting_reload = true
    Sketchup.open_file(@working_copy)
  end

  def self.try_export_current
    return if @export_busy
    return unless @expecting_reload  # 只有等待重载时才通过 timer 触发

    model = Sketchup.active_model
    return unless model && model.entities.count > 0

    current_path = File.expand_path(model.path).tr('\\', '/')
    expected     = File.expand_path(@working_copy).tr('\\', '/')
    return unless current_path == expected

    @expecting_reload = false
    @export_busy = true
    export_current_component
    @export_busy = false
  end

  def self.export_current_component
    return if @current_index >= @entities.length

    info = @entities[@current_index]
    write_status('running', "正在导出: #{info[:display_name]}",
                 @current_index + 1, @entities.length)

    model = Sketchup.active_model
    entity = find_entity_by_lookup_name(model, info[:lookup_name])

    if entity.nil?
      log("找不到实体: #{info[:lookup_name]}")
      info[:status] = 'error'
      @results['failed'] += 1
      advance_export
      return
    end

    # 删除目标之外的所有实体
    to_erase = []
    model.entities.each { |e| to_erase << e if e != entity }
    to_erase.each { |e| e.erase! if e.valid? }
    model.definitions.purge_unused

    # 保存为独立 SKP
    safe_name = info[:display_name].gsub(/[\/\\:*?"<>|]/, '_')
    output_path = File.join(@output_dir, "#{safe_name}.skp")

    begin
      model.save(output_path)
      info[:status] = 'done'
      @results['success'] += 1
      log("已导出: #{output_path}")
    rescue => ex
      info[:status] = 'error'
      @results['failed'] += 1
      log("导出失败 #{info[:display_name]}: #{ex.message}")
    end

    advance_export
  end

  def self.advance_export
    @current_index += 1

    if @current_index >= @entities.length
      finish_job
    else
      # 重新打开工作副本处理下一个
      write_status('running', "准备导出下一个: #{@entities[@current_index][:display_name]}",
                   @current_index, @entities.length)
      UI.start_timer(0.5, false) { open_working_copy }
    end
  end

  # ── 按名称查找实体 ────────────────────────────────────
  def self.find_entity_by_lookup_name(model, lookup_name)
    model.entities.each do |e|
      case e
      when Sketchup::ComponentInstance
        return e if e.definition.name == lookup_name
      when Sketchup::Group
        return e if e.name == lookup_name
      end
    end
    nil
  end

  # ── 完成处理 ──────────────────────────────────────────
  def self.finish_job
    @state = :completed
    total = @entities.length
    write_status('completed',
      "处理完成! 成功导出 #{@results['success']}/#{total} 个组件",
      total, total)
    log("全部完成 — 成功: #{@results['success']}, 失败: #{@results['failed']}")

    # 清理
    begin
      File.delete(JOB_FILE) if File.exist?(JOB_FILE)
      File.delete(@working_copy) if @working_copy && File.exist?(@working_copy)
      suppress = File.join(JOB_DIR, 'suppress_ui')
      File.delete(suppress) if File.exist?(suppress)
    rescue
    end

    # 关闭 SketchUp
    UI.start_timer(2.0, false) do
      begin
        Sketchup.active_model.close(false)
      rescue
      end
    end
  end

  # ── 定时器入口 ────────────────────────────────────────
  log("插件已加载 v1.0 — 等待任务文件: #{JOB_FILE}")

  UI.start_timer(1.0, true) do
    case @state
    when :idle
      detect_job
    when :exporting
      try_export_current
    end
  end
end
