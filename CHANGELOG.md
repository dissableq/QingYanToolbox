# 更新记录

## 5.14.0 — 2026-12-26

- **安全、数据完整性与沙箱/归档/更新器加固（Phase 1）**：加固 AI 沙箱 AST 校验、进程级审计钩子与环境变量隔离；增强 ZIP 目录穿越/绝对路径/炸弹防护、回收备份防撞、跨盘合并与用户「备份」目录放行；完善 `ParamStore` 异常保护与损坏备份、预览批处理撤销防覆盖、更新下载镜像校验/截断拦截/权限退避与 SemVer 预发布比较；修复 Office/文本边界问题并加固安装器参数解析。
- **界面交互升级、可搜索操作栏、响应性与引擎性能（Phase 2）**：新增可搜索操作栏（支持拼音、首字母、多音字与同义词），新增 [app/ui_utils.py](app/ui_utils.py) 统一跨平台打开与下拉体验；PDF 动态页码启用字体子集化、书签拆分保留封面/前言；OCR 推理加锁保护线程安全；WatchFolder 支持并发启停与变更重触发；PDF 导出缓存下划线并保护长编号/前导零/NaN 数值。
- **版本单一来源、声明式注册表与更新/安装器打磨（Phase 3）**：新增 [engine/version.py](engine/version.py) 版本单一来源、[app/page_registry.py](app/page_registry.py) 页面注册表、[engine/registry.py](engine/registry.py) 操作注册表与 [engine/convert_modules/dispatch.py](engine/convert_modules/dispatch.py) 转换单一来源；更新器独立持久化自定义镜像列表（兼容既有配置契约）并优化命名 HTTPS 代理识别；安装器增强旧目录探测、防重复拼接、敏感路径拦截、静默卸载保护与旧快捷方式清理。
- **架构拆分、无界面流水线执行器与质量守卫升级（Phase 4）**：新增 [engine/io_utils.py](engine/io_utils.py) 公共工具、打破 `comment_cleanup`/`macro_cleanup` 循环导入、抽离 UI 内嵌引擎逻辑；将 `ocr_layout`、`pdf_studio_ops`、`print_ops`、`pdf_organizer_dialog`、`app/pages/base.py` 模块化拆分并保留 100% 兼容门面；新增零 `PySide6` 依赖的 [engine/pipeline_runner.py](engine/pipeline_runner.py) 接入 CLI `--pipeline`，修复「清理行尾空格/清理批注与固化表单」在流水线中传递旧路径的缺陷；清理死代码、升级质量守卫并新增 4 组阶段测试（完整测试共 23 组，Windows CI 运行 20 组）。

## 5.13.0 — 2026-12-22

- **修复 PDF 可视化页面整理工作台打开崩溃（`crash.log` 定位）**：
  - 修复 [pdf_page.py](app/pages/features/pdf_page.py) 中 `PdfPage.open_organizer()` 缺失 `import os` 导致的 `NameError: name 'os' is not defined`。
  - 修复 [pdf_organizer_dialog.py](app/pdf_organizer_dialog.py) 连续队列加载 PDF 时调用不存在方法 `_start_load_pdfs` 的潜在缺陷，改为 `_start_load_worker`。
  - 在 [test_maintainability_hardening.py](test_maintainability_hardening.py) 新增基于 `symtable` 的 `test_no_undefined_globals_in_app_and_engine()` 静态守卫，扫描 `app/` 与 `engine/` 全量拦截缺失 `import` 或未定义全局引用。
- **PDF 可视化删除/操作预览与右侧预览抽屉多页翻页（操作总数扩展至 210 项）**：
  - 新增 `PdfOperationPreviewDialog`（[pdf_organizer_dialog.py](app/pdf_organizer_dialog.py)）并重写 `PdfPage.build_preview()` / `do_preview()`：在「删除指定页」、「在指定页前/后插入合并 PDF」、「提取页码范围」、「批量旋转」、「插入空白页」、「页面倒序/奇偶页提取」、「每N页拆分」、「按自定义页码段拆分」、「PDF 合并(含书签目录)」及「双面扫描奇偶交叉合并」中点击「预览处理结果」即可直观查看缩略图（红色叉号=将删除、青框=新插入/合并、虚线=拆分位置，双击可放大核对，左下角可一键跳转页面整理工作台，右下角可直接确认执行）。
  - 升级右侧「预览输出」抽屉（[preview_drawer.py](app/preview_drawer.py)、[base.py](app/pages/base.py)）：多页 PDF 新增「上一页 / 当前页 / 下一页」翻页控件；执行任务前展开预览面板会自动回退预览当前选中的待处理源文件。
- **新增可视化与批量「在指定页前/后插入合并 PDF」（`engine/pdf_studio_ops.py`、`engine/ai_agent.py`、`app/pdf_organizer_dialog.py`、`PdfPage`）**：
  - **工作台可视化操作**：在 `PdfOrganizerDialog` 顶部工具条新增「在选中页前插入 PDF…」「在选中页后插入 PDF…」，支持右键任意页面菜单（前后插入合并 PDF、前后插空白页、旋转、复制、删除、设/撤拆分点、放大查看）、直接拖入外部 PDF 文件到指定缩略图位置以及按 `Delete` 键快速删页。
  - **批处理与 AI 工具联动**：新增 `pdf_insert_pdf_at_page()`（安全支持自插、口令解锁与原子写盘）及 `PdfPage`「在指定页前/后插入合并 PDF」入口（操作总数 `209 → 210`），并同步接入 AI 智能工作台（`pdf_insert_at_page`）。
- **验证覆盖**：[test_v40.py](test_v40.py) 新增 `test_v513_pdf_insert_at_page_visual_preview_and_organizer_fixes` 全面覆盖引擎前后插/自插、工作台打开回归、队列插入与删页、操作预览弹窗标红/高亮标注与多页预览抽屉翻页。

## 5.12.0 — 2026-12-22

- **PDF 可视化页面编排工作台与 11 项合并/拆分/压缩/安全精修能力（操作总数扩展至 209 项，无缝融合 `v5.11.0` 全部能力）**：
  - **新建独立可视化「PDF 页面编排与拆分」弹窗（`app/pdf_organizer_dialog.py`、`PdfPage` / `MergePage` 入口）**：异步渲染单个或多个 PDF 缩略图网格，支持拖拽调序、多选左/右旋转 90°、复制当前页、插入空白页、删除页、双击放大精览、在任意页后点击标记/取消红色分割点，并一键**无损合并导出**、**按选中页提取导出**或**按标记点直接拆分为多份 PDF**（已修正列表重建后的光标锚点同步问题）。
  - **PDF 合并与拆分全面增强（`engine/pdf_studio_ops.py`、`engine/merge_ops.py`、`PdfPage`、`MergePage`）**：
    - **PDF 合并（含书签目录）**：按文件顺序自动生成一级目录书签并嵌套保留各源文件原有子级书签结构（同时保留「合并与拆分」页原有 `PDF 合并` 自动书签与结果定位能力）。
    - **双面扫描奇偶交叉合并**：将奇数面（正面）PDF 与偶数面（背面，可选勾选反转倒序）交替拼接还原完整双面文档。
    - **按自定义页码段拆分**：支持 `1-3; 4-7; 8-` 等多段分号语法自由拆成多个指定文件。
    - **按书签目录拆分**：按一级书签或指定层级自动切分章节（可选将章节标题写入输出文件名）。
    - **按目标大小（MB）拆分**：按上限体积自动分组并写入多份 PDF（超限单页保底独立成卷）。
  - **强力瘦身压缩、动态页码与单页盖章/电子签名**：
    - **强力瘦身压缩（大图/扫描件）**：保留可选中文字层与矢量结构，仅对高分辨率嵌入光栅图像按 `180 / 144 / 100 DPI` 重采样压缩（JPEG 质量可控）。
    - **添加动态页码**：支持自定义模板（如 `第 {page} 页 / 共 {total} 页`）、6 种对齐位置、起始页码、字号、字体颜色及「跳过首页（封面不标页码）」。
    - **单页盖章 / 电子签名**：支持将透明底 PNG/JPG 印章或手写签名叠加到全部/首页/末页/指定页码，支持 5 种位置预设、宽度比例与不透明度设置。
  - **永久隐私涂黑、防复制固化与批注/表单清理（`engine/ai_agent.py` 联动同步）**：
    - **敏感信息永久涂黑脱敏**：基于 PyMuPDF `add_redact_annot` + `apply_redactions()` 真正从底层内容流物理删除隐私文字（支持预设手机号/身份证/邮箱/银行卡及自定义关键词或正则，而非表层遮挡框）。
    - **防复制防编辑（转图片 PDF）**：按 `150 / 200 / 300 DPI` 栅格化重新封包为纯图 PDF，不可复制或提取正文文字。
    - **清理批注与固化表单**：按选项移除审阅批注及/或将交互表单控件外观永久烘焙进静态页面。
- **验证覆盖**：`test_v40.py` 新增 `test_v512_pdf_studio_and_organizer` 完整校验 11 项 PDF 引擎/UI/AI 工作台分发与页面编排弹窗交互（包含连续插空/复制后切换页后分割点的光标同步检查）；`test_regress.py` 同步校验 `209` 项操作入口；同步通过 `test_v511_features.py`、`test_maintainability_hardening.py` 与全量 19 组测试。

## 5.11.0 — 2026-12-20

- **Windows 11 风格自动加粗全局滚动条（`app/fluent_scrollbar.py`、`app/design.py`）**：保持 `14px` 透明热区（零抖动），平时贴边绘制 `3px` 纤细圆角滑块、轨道透明；悬停约 `130ms` 平滑加粗至 `8px` 并淡入圆角轨道，拖拽切换主题强调色且锁定不缩回，移出平滑回细，全面兼容深浅主题与离屏测试。
- **按需「检查更新」与智能网络选路（`engine/update_ops.py`、`app/update_dialog.py`、`engine/store.py`）**：
  - 严格保持启动与日常使用零联网，仅在用户主动点击「检查更新」时请求公开 Release；
  - 默认「自动选择」并发探测 GitHub 直连/系统代理与内置国内公益加速节点（`gh-proxy.com`、`gh-proxy.org`、`gh.llkk.cc`、`hk.gh-proxy.com`、`edgeone.gh-proxy.com`、`v6.gh-proxy.com`），支持自定义正向代理/镜像前缀、多节点回退取消下载与 `SHA256SUMS.txt` 校验；接入顶栏、「关于」页、「全局设置」页与 `Ctrl+K` 命令面板。
- **扩展办公工具中心与 7 大离线引擎（`app/advanced_tools_dialog.py`、`engine/`）**：
  - 新增后台异步线程防卡顿、拖放输入、底栏进度条与「打开输出目录」，集成 `Excel 对账/合并`（`reconcile_ops.py`）、`证照/票据拼版`（`imposition_ops.py`）、`发票台账/重命名`（`invoice_ops.py`）、`印章/扫描增强`（`stamp_ops.py`，先去红章再去阴影漂白 + EXIF 旋正 + 原子写盘）、`自动监控目录`（`watch_folder.py`，Qt `Signal` 跨线程安全）、`批量模板套打`（`mail_merge_ops.py`，保格式跨 run 替换正文/嵌套表/页眉页脚并转义 Windows 保留名）、`压缩包/PDF书签`（`archive_ops.py`，GB18030/UTF-8 安全解压防符号链接与 Zip Slip + 带一级书签 PDF 合并）；
  - 同步接入 `Ctrl+K` 命令面板、`MergePage`（补齐拖放、清空列表、打开输出位置与 PDF 自动书签选项）、`engine/ops.py` UTF-8 标志位判定及 AI 沙箱白名单。
- **AI 智能工作台与稳定性加固（`engine/web_ai_bridge.py`、`app/web_ai_dialog.py`、`app/pages/ai_page.py`、`engine/ai_ops.py`、`engine/store.py`、`engine/ocr_ops.py`、`engine/backups.py`）**：
  - 新增 7 大国内网页 AI 免 Key 反代桥接、模型列表拉取、自定义需求模板增删预览弹窗、执行报告导出与 `Ctrl+Enter` 快捷执行；
  - 加强存储并发锁与 Windows `PermissionError` 退避重试、OCR 线程安全与 EXIF 旋正、`o1/o3/o4` 推理模型参数保护及 `Retry-After` 退避。
- **验证覆盖**：新增 `test_maintainability_hardening.py`（19 项）与 `test_v511_features.py`（20 项）并纳入 CI 与 `verify.py` 默认测试集。

## 5.10.0 — 2026-12-17

- **扫描件 PDF/图片高精度转 Excel 与版面还原 Word（方案 A + B，操作总数扩展至 198 项）**：
  - **新建 `engine/ocr_layout.py` 与图像增强管线**：离线引入自动轻微纠偏（OpenCV ±12° 霍夫线段加权中位角检测）与 LAB 底灰光照均衡/局部对比度增强（保留文字灰度边缘不做破坏性二值化），并调优 RapidOCR 阈值提升表格孤立 1–2 位数字召回。
  - **新增「图片 → Excel (离线 OCR)」与「扫描 PDF → Excel (离线 OCR)」（`engine/ocr_ops.py`、`app/pages/convert_page.py`、`engine/convert_modules/dispatch.py`、`engine/ai_agent.py`）**：基于 OpenCV 形态学网格线检测与连通域壁检还原有框线表格（含横纵**合并单元格**），无框线/三线表自动切换 1D 水平投影聚类分列；数值自动转为可求和真数字，支持表头加粗、列宽匹配及**跨页同表头表格合并**选项。
  - **升级「图片 / 扫描 PDF → Word (离线 OCR)」版面与表格还原**：同一页按从上到下阅读顺序拆分为正文与表格，自动重建可编辑带边框 Word 表格（含合并单元格）、居中/分级标题及按行距缩进合并的自然段。
  - **普通 `PDF → Word / Excel` 扫描件自动 OCR 兜底（`engine/convert_modules/pdf_export.py`）**：`ConvertPage` 默认启用 `auto_ocr` 开关，检测到纯图片无文字/无矢量表 PDF 时自动无感衔接离线 OCR 重建（直调引擎未开启 `auto_ocr` 时保持原有显式失败契约）。
  - **可选「AI 视觉大模型高精度模式」（默认关闭）**：面对潦草手写体、盖章遮挡或极复杂合并表时，可一键勾选复用「AI 智能工作台」配置的视觉模型（支持本地 Ollama `Qwen2.5-VL` 或兼容多模态接口）直出结构化 JSON/Markdown 表格与文档，未勾选时保持严格零联网。
- **验证覆盖**：`test_regress.py` 同步校验 `198` 项操作，`test_v40.py` 新增 `test_v510_scan_pdf_ocr_to_word_excel_and_vision` 全面验证有线/合并格/跨页合并/无线分列/纠偏去灰/混排版面还原 Word/自动兜底及 AI 视觉模式。

## 5.9.0 — 2026-12-17

- **所见即所得打印内容预览、队列重排/旋转与直出 PDF（`engine/print_ops.py`、`app/print_preview_dialog.py`、`app/pages/print_page.py`）**：
  - **真实纸张内容预览引擎（`render_print_preview()`）**：离线复用与实际打印完全一致的 `compose_nup_sheets` 排版、N 合 1 网格、旋转、自动方向及边距规则渲染每一张出纸画面，同时支持「单文件独立」与「多文件合并拼版」，预览会话内自动缓存 Office 转 PDF 产物；大批量时先加载前 12 张并精准统计总张数，点击「加载全部」按需补齐。
  - **实时预览调序弹窗（`PrintPreviewDialog`）**：在「批量打印」版式卡片与底部操作条点击 **「内容预览与调序」** 打开独立工作台：右侧支持翻页、缩略图快跳、左键拖拽平移、`Ctrl+滚轮`/按钮缩放（适应窗口 / `100%`）；左侧内置 **拖放/上移/下移/置顶/按名称排序/移除文件**、**单文件顺时针旋转 90°**（同步应用于实际 GDI 打印与多文件合并）以及纸张方向、纸张尺寸、几合几、合并方式、裁剪线、文件名标注、缩放、边距、色彩、页码奇偶与文本字号实时联动调节，并支持 **「导出预览 PDF…」**（`export_print_sheets_to_pdf()`）与 **「确认并开始打印」**。
- **全局易拖拽滚动条与表单滚轮防劫持（`app/design.py`、`app/pages/base.py`）**：
  - **加宽与高对比度滚动条滑块**：全软件垂直/水平滚动条滑槽增至 `14px`、滑块最小长度增至 `44px` 并配深浅双主题明显对比与悬停/按压态，触控板或鼠标滚轮不可用时也能轻松抓握上下拖动。
  - **表单滚轮透传（`_WheelPassComboBox` / `install_scroll_wheel_guard`）**：关闭状态的下拉框与表单微调框不再劫持页面滚轮或误改已选项，滚动顺畅透传至外层表单滚动区；同时加高左侧已选文件清单高度。
- **回归验证**：`test_v40.py` 新增 `test_v59_print_content_preview_reorder_and_scrollbars`，`test_print_virtual.py` 扩展至 36 项验证单文件旋转打印、混合文件预览与导出合并 PDF。

## 5.8.1 — 2026-12-17

- **批量打印清晰度全面升级至 300/600 DPI 与逐页流式输出（`engine/print_ops.py`、`app/pages/print_page.py`）**：
  - **默认 300 DPI 高清 + 600 DPI 超清档**：`normalize_print_options` 新增 `print_dpi`（`200 / 300 / 600`，默认 `300 DPI`，像素密度提升至旧版 `150 DPI` 的 4 倍），`600 DPI` 档可与激光打印机原生分辨率 1:1 对齐；N 合 1 拼版画布上限同步放开至目标 `print_dpi`（不再锁死 200 DPI），子页按网格自适应高分渲染后精细下采样。
  - **Windows GDI `HALFTONE` 缩放**：每页渲染前调用 `SetStretchBltMode(HALFTONE)` + `SetBrushOrgEx(0, 0)`，显著消除小字与表格细线缩放模糊。
  - **逐页流式输出与原生灰度渲染**：1 合 1 PDF / Office 打印改由 `_gdi_print_pdf_streaming()` 逐页按需渲染并立刻释放内存（支持超长文档不爆内存，黑白模式直接调用 `pymupdf.csGRAY` 单通道加速渲染）。
  - **智能自动边距**：页边距新增默认「自动（文档原边距 · 图片/拼版留边距）」选项，1 合 1 PDF / Office 不再额外叠加外边距导致二次缩小，图片/文本保持 `10mm`、N 合 1 保持 `6mm`。
  - **回归验证**：`test_print_virtual.py` 扩展至 33 项验证默认 `300 DPI` 与 `600 DPI` 实际嵌入像素尺寸，`test_v40.py` 新增 `test_v581_high_dpi_print_sharpness`。

## 5.8.0 — 2026-12-13

- **批量打印样式、拼版与实时排版预览全面增强（`engine/print_ops.py`、`app/pages/print_page.py`、`test_print_virtual.py`、`test_v40.py`）**：
  - **纸张方向与尺寸切换（Windows `DEVMODE`）**：支持选择 `纵向（竖版）` / `横向（横版）` / `自动（按内容宽窄）` 以及 `跟随打印机默认` / `A4` / `A3` / `A5` / `B5` / `Letter` 纸张规格，打印前动态配置打印机 `DEVMODE` 并重新计算纸张幅面。
  - **N 合 1 拼版与跨文件合并排印**：新增 `1 / 2 / 4 / 6 / 9 合 1` 拼版网格与「**多文件合并拼版（不同文件排进同一张纸）**」模式（`print_files_combined()`），支持把多张图片、PDF、Office（含批内 `ComOfficeSession` 复用）及纯文本混合排进同一组纸张，并支持印刷浅灰虚线**裁剪分隔线**与**格底文件名/页码标注**。
  - **双面、黑白、缩放、边距与页码筛选**：新增**单面 / 双面长边 / 双面短边**打印、**彩色 / 黑白灰度**（硬件标识 + 真灰度重采样）、**适应页面 / 铺满填充 / 原始尺寸**缩放、**标准(10mm) / 窄(5mm) / 宽(18mm) / 无边距(0mm)**、**页码范围与奇偶页筛选**（支持 `1-3, 5`、`仅奇数页`、`仅偶数页`）、**逐份/逐页打印排序**与 **纯文本正文字号（8–20pt）**。
  - **实时排版示意图与扩展预览**：在「批量打印」页内置实时绘图的 `_PrintLayoutPreview` 纸张网格预览卡片，选项调整时即时联动；升级「预览处理结果」估算跨文件合并张数与样式摘要；全面扩展 `test_print_virtual.py`（31 项真实 `Microsoft Print to PDF` 验证）与 `test_v40.py`（`test_v58_print_styles_and_nup`）。

## 5.7.1 — 2026-12-13

- **修复启动瞬间闪出多余小窗、主窗口后台隐藏与单实例静默退出问题**：
  - **消除 84 个启动闪窗与孤立顶层控件（`app/pages/base.py`、`app/design.py`、`app/home_workspace.py`、`app/pages/special/settings_page.py`）**：修正 `FunctionPage._build_ui()` 与 `PageHeader.__init__()` 中子控件/表单布局尚未挂载至父控件即调用 `setVisible(True)` 的缺陷，初始化期不再于桌面中心闪烁弹出 84 个临时独立小窗口；补全隐藏兼容控件的父级绑定，彻底清零非主窗口孤立顶层控件。
  - **窗口恢复坐标钳位、前台激活与单实例唤醒（`app/main.py`）**：恢复窗口尺寸/坐标时增加 `_clamp_window_geometry()` 屏幕可用工作区钳位与最大化状态记忆，避免因负坐标（如 `pos=[0, -8]`）或失效多屏坐标导致窗口错位；启动显示后显式执行 `raise_()` + `activateWindow()` 确保稳定弹出到前台；单实例锁 `_acquire_single_instance()` 检测到程序已运行时通过 `_focus_existing_instance()` 自动还原并前置已有主窗口，不再静默消失。
  - **新增防回归验证（`test_v40.py`）**：新增 `test_v571_zero_startup_flash_and_foreground` 断言 `MainWindow` 初始化期顶层 `QEvent.Show` 事件数为 `0` 且无孤立顶层控件泄漏，并实机验证真机桌面窗口正常激活。

## 5.7.0 — 2026-12-13

- **全面安全加固、原子写盘、性能协同、诊断观测与模块拆分**：
  - **共享安全原语（`engine/safety.py`）**：新增并发安全路径防撞 `unique_output_path()`（线程锁 + 30 秒路径预留表）、压缩包符号链接检测 `is_zip_symlink()`、路径穿越校验 `safe_extract_member_path()`、禁用实体与 `DOCTYPE/DTD` 声明的安全 XML 解析 `safe_xml_fromstring()`、统一 PDF 解密打开与口令校验 `open_pdf_reader()`，以及支持写入前关闭占用句柄的 `atomic_save(..., close_handles=())` 与 `atomic_write_pdf()`。
  - **归档/XML/PDF/AI 全链路加固（`engine/ops.py`、`engine/office_ops.py`、`engine/ops_modules/`、`engine/comment_cleanup.py`、`engine/macro_cleanup.py`、`engine/unified_replace.py`、`engine/ai_ops.py`）**：`process_zip()` 解压前整包预检并拒绝 `..`/盘符/符号链接条目；Word/Excel/PPT/PDF 各处理器共 20 余处写盘全面切换原子替换（`pdf_ops` 拆分仅在最后分块关闭 `reader` 句柄，消除 Windows 原地修改 `[WinError 32]`）；XML 处理器统一切换 `safe_xml_fromstring()`；`ai_ops` 新增 `_validate_ai_base_url()`，严格限定 `http://` / `https://` 与有效主机名。
  - **流式预览限流与打印 COM 复用（`app/preview_drawer.py`、`engine/print_ops.py`、`engine/core.py`）**：新增有界流式读头 `ops.read_text_head()` 并接入大文本/CSV 预览（图片预览超过 40 MB 自动拦截提示外链打开）；`print_ops._office_to_pdf()` 复用 `convert_ops` 实现并支持 `BatchWorker` 批量打印期间复用同一 Office COM 会话实例。
  - **滚动日志、扩展冒烟与 CLI 自省（`app/main.py`、`smoke_test.py`、`app/cli.py`、`main.py`）**：`_setup_logging()` 升级为按 `APPDATA` 目录去重管理的 2 MB × 3 滚动文件日志并转发 Qt 日志至 `qingyan.qt`；`smoke_test.py` 新增离线 `charset-normalizer`、DPAPI、`rapidocr_onnxruntime` 与 AI 沙箱专项自检（共 24 项）；CLI 新增 `-h/--help`、`-V/--version` 与 `--list-pipelines`。
  - **大型模块与共享控件拆分（`app/pages/base.py`、`app/pages/features/`、`engine/convert_modules/`）**：抽取共享 `make_combo()` 消除重复定义；将 2,004 行的 `app/pages/feature_pages.py` 拆分为 `app/pages/features/` 下 9 个独立功能页模块（保留兼容导出门面与 `test_regress.py` 严格非空 AST 校验）；将 1,859 行的 `engine/convert_ops.py` 拆分为 `engine/convert_modules/` 无环分层子包并保留全部 52 个兼容导出符号。
  - **回归验证**：在 `test_v40.py` 新增 `test_v57_hardening_perf_modular` 覆盖上述 10 项安全、并发、预览、打印、日志、CLI 与模块化验证。

## 5.6.0 — 2026-12-13

- **P3 架构收口、性能协同与发行统一优化**：
  - **主程序与安装包统一命名 + 旧版自动迁移（`青雁批量工具箱.spec`、`installer_entry.py`、`make_installer.py`、`scripts/release.py`、`version_info.py`、`main.py`）**：将打包入口由历史 `青雁批量工具箱v3.exe` 正式更名为 `青雁批量工具箱.exe`，默认安装路径收口为 `%LOCALAPPDATA%\Programs\青雁批量工具箱`；安装器同时识别并原子升级旧版 `v3` 安装目录与清单，自动清理残留 `青雁批量工具箱v3.exe` 与旧版快捷方式，并在覆盖失败时完整回滚恢复旧程序；卸载脚本同步兼容新旧安装清单。
  - **Office COM 批处理会话复用（`engine/convert_ops.py`、`engine/core.py`）**：在 `engine/convert_ops.py` 新增线程局部 `ComOfficeSession` 上下文管理器并接入 `BatchWorker` 批量格式转换调度，同一批量转换任务中的多份 Word/Excel/PPT 复用单个 COM 实例、逐篇释放文档对象并在单次异常时自动销毁重建后重试，同时将静默吞错改为结构化调试日志记录（修复 `_com_read_text()` 对 PowerPoint 设置 `Visible` 触发无谓异常的问题）。
  - **大模块结构化拆分（`app/pages/special/`、`engine/ops_modules/`）**：将超过 2,100 行的 `app/pages/special_pages.py` 与 `engine/advanced_ops.py` 按领域拆分至独立子模块包（每文件控制在 450 行以内），并在原入口保留完整向后兼容导出与全部内部辅助符号。
  - **编码检测依赖精简（`engine/ops.py`、`engine/ai_sandbox.py`、`requirements.txt`、`THIRD_PARTY_NOTICES.md`）**：将 `detect_encoding()` 回退检测统一切换至已在依赖树内的 `charset_normalizer`，移除冗余的 `chardet` 依赖与第三方声明。
  - **扩展验证**：更新 `test_quality.py` 新增旧版 `v3` 升级迁移与失败回滚专项用例，在 `test_v40.py` 新增 `test_v56_p3_modular_com_migration_deps`，核验许可证收集（`scripts/collect_licenses.py`）及安装向导/主界面原生截图。

## 5.5.0 — 2026-12-13

- **P2 核心办公能力与系统集成升级**（操作数扩展至 196 项）：
  - **离线 OCR 双层可搜索 PDF（`engine/ocr_ops.py`、`engine/convert_ops.py`、`app/pages/convert_page.py`、`engine/ai_agent.py`）**：基于 RapidOCR 识别框坐标与 PyMuPDF `china-s` 隐藏文字层（`render_mode=3`），新增「图片 → 双层可搜索 PDF (离线 OCR)」与「扫描 PDF → 双层可搜索 PDF (离线 OCR)」，并同步接入 AI 工作台内置工具链（`ocr_to_searchable_pdf`），在完整保留原图版面基础上赋予 PDF 直接选中复制与全文搜索能力。
  - **输出文件内嵌即时预览抽屉（`app/preview_drawer.py`、`app/pages/base.py`、`app/pages/ai_page.py`）**：功能页与 AI 智能工作台右上角新增「预览输出 / 即时预览」开关，无需跳转外部软件即可在底部可调分栏抽屉内查看图片、PDF 首页渲染、Word/PPT/文本正文与 Excel/CSV 前 25 行表格预览。
  - **AI SSE 流式实时反馈与多轮微调对话（`engine/ai_ops.py`、`engine/ai_agent.py`、`app/pages/ai_page.py`）**：新增 `chat_completion_stream()` 支持 OpenAI 兼容 SSE 增量推流并在不支持 `stream` 时自动回退；工作台支持实时显示 AI 规划碎片并在任务完成后弹出「基于当前产出继续微调」输入框与「新对话」重置按钮，携带历史摘要与上轮产出文件路径持续迭代。
  - **Windows 资源管理器 HKCU 右键菜单与无界面 CLI 流水线（`app/shell_integration.py`、`app/cli.py`、`installer_entry.py`、`app/pages/special_pages.py`、`main.py`、`app/main.py`）**：仅写入当前用户 `HKCU\Software\Classes`（零 UAC 权限，安装向导提供默认不勾选的可选开关，设置页支持一键开关，卸载时精确清理）；支持右键直接带入首页智能分诊，并支持 `--pipeline <方案名> --input <路径> [--out <目录>]` 命令行无界面批处理。
  - **扩展验证**：同步更新 `test_regress.py` 操作总数校验（`194 -> 196`），在 `test_v40.py` 新增 `test_v55_p2_ocr_preview_ai_shell_cli`，并完成 4 张原生 Windows 截图视觉审阅。

## 5.4.0 — 2026-12-13

- **P1 安全与性能全面加固**：
  - **Windows DPAPI 凭据加密与平滑迁移（`engine/crypto.py`、`engine/store.py`）**：持久化保存 AI API Key 时通过当前用户 Windows DPAPI（`CryptProtectData`/`CryptUnprotectData` + `CRYPTPROTECT_UI_FORBIDDEN`）以 `dpapi:...` 密文形态写入 `params.json`；加载旧版明文 Key 时自动无缝迁移加密，勾选「仅本次会话保存 Key」仍保持零落盘。
  - **AI 沙箱子进程隔离、超时强杀与读路径白名单（`main.py`、`engine/ai_sandbox.py`）**：复杂 Python 沙箱脚本改为在独立无窗子进程（`--_qy-sandbox-worker`）中执行，死循环或卡死脚本触发可配置超时或取消信号时可即时终止子进程；在 `_sandbox_audit_hook` 与 `_SafePyMuPDF` 中新增严格读路径白名单，除 `INPUT_FILES`、`OUT_DIR` 及运行库必需目录外，明确拦截读取 `%APPDATA%\QingYanBatchToolbox`（如 `params.json`）及外部敏感文件，并通过 stdin/stdout JSON IPC 保持 `ai_ask` 回调兼容。
  - **AI 请求指数退避重试（`engine/ai_ops.py`）**：`chat_completion()` 对 HTTP `429/502/503/504`、超时与瞬时网络异常自动执行指数退避重试（最多 2 次），对 `HTTP 401` 鉴权错误立即失败不无谓重试。
  - **台账索引缓存与首屏延迟加载（`engine/store.py`、`app/pages/special_pages.py`、`app/main.py`）**：在台账目录外维护轻量 `records_index.json` 汇总索引避免重复全量解析数百个 JSON，`load_recent()` 与「任务台账」直接复用索引；将「任务台账」「回收站」与「全局设置」方案表的首次全表填充延后至首次访问时执行，保持全页面实例兼容同时降低冷启动耗时。
  - **多步任务持久化撤销栈（`engine/core.py`、`app/pages/base.py`、`app/pages/special_pages.py`）**：每次批处理都将 `undo_actions` 同步持久化至各自台账记录 JSON；「任务台账」新增第 7 列「可撤销」与「撤销选中任务」按钮，可跨多次任务选择任意尚存撤销记录的任务单独回退并同步更新台账与 `last_undo.json`。
  - **受控并发批处理引擎（`engine/core.py`、`app/pages/base.py`、`app/pages/special_pages.py`）**：「全局设置」新增「批处理并发」选择器（1 / 2 / 4 / 6 / 8 线程，支持持久化）；`BatchWorker` 对图片/PDF/文本及 Office 独立单文件批处理启用受控线程池提速，同时自动将 Office 格式转换、打印、重命名、清理合并与 OCR 强制保持单线程以确保稳定。
  - **扩展验证**：在 `test_v40.py` 新增 `test_v54_p1_security_and_performance`，覆盖 DPAPI 加解密与明文迁移、沙箱死循环超时/取消/防越界读、`chat_completion` 重试策略、索引缓存与延后加载、多任务跨步撤销与并发工作池，并完成原生截图审阅。

## 5.3.0 — 2026-12-13

- **P0 交互质感与桌面体验全面提升**：
  - **首页全局文件拖放智能分诊（`app/home_workspace.py`、`app/pages/special_pages.py`、`app/main.py`）**：支持直接将 PDF / 图片 / Word / Excel / PPT / 文本文件或文件夹拖入首页，Hero 卡片即时呈现青黛虚线拖放高亮并展开「智能推荐入口条」（例如识别 PDF 自动推荐离线 OCR 转 Word、拆分加密或交给 AI），点击即可通过 `MainWindow.goto_with_files()` 自动定位页面并直接带入文件。
  - **离线拼音首字母 + 空格多词 + 同义词智能检索（`app/search_utils.py`、`app/command_palette.py`、`app/home_workspace.py`）**：零外部依赖基于 GB2312 首字母表与常用多音字映射实现离线检索增强——在 `Ctrl+K` 命令面板与首页筛选框中输入 `tm`（脱敏）、`hb`（合并）、`cmm`（重命名）、`pdf sy`（PDF 水印）或同义词 `变小`（压缩），均按相关度与近期使用频次智能置顶排序。
  - **非阻塞悬浮 Toast 提示与自适应布局（`app/toast.py`、`app/pages/base.py`）**：新增右下角胶囊式悬浮 `ToastHost`（支持 `info/ok/warn/fail` 四种语义状态图标与淡入渐隐，不抢焦点、不遮挡点击），覆盖主题切换、收藏、方案保存/重置、文件带入与任务完成反馈；首页 Hero 卡片随窗口宽度自动在 `1×4` 与 `2×2` 间自适应切换。
  - **Windows 原生暗色标题栏与弹窗主题化（`app/win32_dwm.py`、`app/design.py`）**：新增 DWM API 辅助模块并在全局安装 `WindowChromeFilter`，切换深色模式后主窗口、命令面板、备份弹窗及 `QMessageBox` / `QInputDialog` 同步启用 Windows 原生暗色标题栏与圆角窗框。
  - **扩展验证**：在 `test_v40.py` 新增 `test_v53_p0_ux_triage_search_toast_dwm`，完成 4 张原生截图审阅与全量 17 组验证。

## 5.2.0 — 2026-12-12

- **全站 23 页深度精细化、深浅色与强调色动态重绘、特殊页卡片升级及安装器动效完善**：
  - **公共 `PageHeader` 徽章页头与全站动态换肤联动（`app/design.py`、`app/main.py`）**：抽离可复用的 `38×38` `2× HiDPI` 柔色双色调页头组件 `PageHeader` 并接入全部非首页页面；修复暗色模式右侧滚动条轨道亮线问题，收口 `2px` 聚焦描边、表格悬停与统计指标/步骤徽章语义样式；`apply_design()` 现可在切换深浅主题或强调色后自动重绘全站页头徽章、图标、空态浮层及底部状态条图标（`status_ok` / `clock` + 平滑进度动画）。
  - **核心功能页与弹框精细打磨（`app/home_workspace.py`、`app/pages/base.py`、`app/pages/ai_page.py`、`app/pages/unified_page.py`、`app/backup_dialog.py`）**：首页 Hero 快捷卡在 150% DPI 缩放下自适应高度零裁切；`FunctionPage` 补全全部动作/横幅图标、动态主题刷新及完成横幅/操作提示淡入动画；AI 工作台补齐双表居中空态提示（并安全防护初始化/销毁时序）；统一替换增加拖放区标头与主次 CTA 图标联动；备份管理弹窗接入 `PageHeader` 徽章与按钮图标。
  - **全量特殊页面体系升级（`app/pages/special_pages.py`）**：
    - `SettingsPage` 新增激活强调色胶囊标签与无行号、时间列完整展示的参数方案表；
    - `RecordsPage` 升级为 5 张圆角阴影 KPI `statCard` 指标卡、带搜索图标筛选条与列宽自适应表头；
    - `HelpPage` 升级为滚动分步圆形编号卡与问答卡片；`AboutPage` 升级为 `56px` 品牌徽章展示区与 2×2 理念卡片网格；
    - `PipelinePage`、`MergePage`、`OfficeTemplatesPage`、`TrashPage`、`ToolsPage` 全面统一卡片容器与底部精简动作条。
  - **安装程序启动页与步骤时间轴动效（`installer_entry.py`）**：抽离共享 `_paint_brand_emblem` 为无边框启动页植入 `42×42` 青瓷飞燕徽章并对齐排版；`_StepTimeline` 引入 `QVariantAnimation` 步骤连接线平滑推进动画，按钮补充按压反馈。
  - **扩展验证**：`test_v40.py` 新增 `test_v52_atelier_full_surface_polish`，自动化核验全站 `PageHeader`、暗色滚动条修复、主题强调色切换与特殊页指标结构；完成 16 张含深浅切换与 `150% HiDPI` 原生截图复核。

## 5.1.0 — 2026-12-12

- **温润圆角视觉、自然动效、全套 `2× HiDPI` 矢量图标与符号全面清理**：
  - **全套 `2× HiDPI` 双色调矢量图标重绘（`app/icons.py`）**：基于统一 `24×24` 矢量画板、圆润线帽/拐角与轻柔和色双层填充（`2.0×` 像素比输出），重绘并扩充全部 44 枚应用、动作与状态图标（含新增 `upload` / `star_outline` / `status_ok` / `status_fail` / `status_warn` / `status_skip` / `backup` / `undo` / `refresh` / `play` / `clock` / `folder_open` 及 `get_medallion_pixmap` 徽章生成器），彻底告别字母拼字与低清锯齿。
  - **温润大圆角与统一控件箭头 SVG（`app/theme.py`、`app/design.py`、`app/assets/*.svg`）**：柔和提升浅色宣纸层次与圆角几何（Hero 卡片 `20px`、表面卡与拖放区 `16px`、工具卡片 `15px`、按钮与输入框 `10px`、复选框 `6px`、全胶囊滚动条）；补齐 `chevron_up.svg`、`chevron_down.svg` 与新版圆角 `check.svg` / `chevron.svg`，统一 `QSpinBox`、`QComboBox` 与带下拉菜单按钮指示器。
  - **丝滑动效系统（`app/motion.py`）**：新增侧栏宽度平滑折叠（`216px ⇄ 64px`）、页面切换柔和淡入、`CommandPaletteDialog` 浮现动画与轻柔和阴影，并自动适配 `QT_QPA_PLATFORM=offscreen` 零延迟测试模式。
  - **自然初始界面与符号除瑕（`app/main.py`、`app/home_workspace.py`、`app/pages/base.py`、`app/pages/special_pages.py`、`app/command_palette.py`）**：
    - 移除原侧栏顶部的重复「首页」与冗余搜索叠加：升级为「`2×2` 快捷工坊（AI 工作台 / 统一替换 / 格式转换 / 流水线）」卡片网格（侧栏折叠时自动隐藏）；首页合并冗余搜索框为单行「分类胶囊 + 轻量列表筛选」，空收藏时自动折叠空白占位墙。
    - 全面清除界面中的生硬字符符号（`✔ ✘ ⚠ ✕ ▾ ① ② ③ ● ○ ↑↓`），改为矢量状态图标、清晰文字提示与键盘说明。
  - **安装程序与启动卡片润色（`installer_entry.py`）**：新增自定义 `QPainter` 抗锯齿圆角复选框 `_SmoothCheckBox`、双层青瓷飞燕徽章 `_BrandEmblem`、矢量柔光要点圆点 `_RailDot`，升级 `14px` 圆角表面卡与 `10px` 控件，并加入页面淡入与进度条平滑滑动动画。

## 5.0.0 — 2026-12-12

- **「青瓷工坊（Porcelain & Ink Atelier）」全套 UI 与安装向导从零重构**：
  - **统一设计语言与配色体系**：主界面与安装向导全面告别旧版紫蓝暗侧栏与厚重 `QGroupBox` 线框，采用「冷宣纸底（`#F5F6F4`）+ 纯白纸张卡片 + 深青黛/青瓷（`#0F6B6B`）主强调色」以及暗夜「墨石青黛」双套主题，内置 7 种东方雅致强调色预设（青黛/天青/松烟/靛蓝/朱砂/赭石/玄墨）。
  - **浅青瓷双区侧栏与 52px 轻盈顶栏**：顶部置顶常用直达入口（首页 / AI 工作台 / 统一替换 / 格式转换），左侧 3px 青黛指示条精确标识当前位置，支持一键收起为 64px 极简图标条；顶栏居中呈现 `Ctrl+K` 命令搜索框。
  - **去线框化触觉拖放区与全高结果台**：重构首页工作台（无冗余花哨装饰的直觉快捷入口与清晰工具网格）、功能页（宽敞虚线 Dropzone 拖放区 + 白纸参数台 + 全高结果卡片）、AI 工作台、统一替换、全局设置及备份管理弹窗。
  - **现代双栏安装向导与启动页（`installer_entry.py`）**：全新 `880×550` 左右双栏设计——左侧深青黛品牌视觉栏与实时 3 步状态时间轴（配置安装 → 写入程序 → 准备就绪），右侧三页向导搭配磁盘空间仪表条与原子部署保障提示，外加全新无边框极简启动卡片；静默安装、覆盖更新、回滚与卸载逻辑 100% 保持稳定兼容。
- **质量与回归验证**：补充 `test_v40.py` 对新默认配色、固定侧栏联动、Dropzone 属性与安装向导全流程 GUI 状态机的自动化校验，全量 17 组测试与 12 张实机界面截图核验通过。

## 4.1.0 — 2026-12-12

- **AI 智能工作台重构为「输入需求 → 直出最终文件」自主执行工作台**：
  - 彻底简化交互流程：移除固定 6 模式表单选择，改为「可选拖入文件 + 直接输入大白话需求 + 一键直出最终文件」（附 6 个可点击场景示例）。
  - 新增样式化文档直出构建器（`engine/ai_builders.py`）：支持直接输出带中文排版的 Word（`.docx`）、Excel（`.xlsx`，含表头样式/斑马纹/公式保留）、PowerPoint（`.pptx` 16:9）、PDF（`.pdf`，基于 `pymupdf.Story` 支持中文多页）与纯文本/Markdown/CSV/JSON。
  - 新增混合执行智能体（`engine/ai_agent.py`）：AI 可自动读取输入文件概况（含扫描件离线 OCR）、编排并串联工具箱内置批处理能力、调用逐文件批处理，并在允许时于安全沙箱中完成复杂聚合与定制输出；内置脚本报错自动修复（最多自动重试 2 次）。
  - 新增 AST 校验与线程级审计钩子安全沙箱（`engine/ai_sandbox.py`）：严格限制模块白名单、屏蔽双下划线属性逃逸与系统调用、限制一切写入仅限输出目录及其 `_work_tmp`、禁止脚本擅自联网。
  - 安全保护：默认输出到独立目录、绝不改动原文件；提供可选「执行前先预览方案」「允许原地修改/重命名（自动备份可撤销）」「允许安全沙箱脚本」开关；产出文件双击即可直接打开。
- **回归测试与文档**：扩展 `test_v40.py` 全面校验 5 种文件生成器、沙箱防御向量、串联自愈流程与新版工作台控件，更新首页/帮助描述与使用文档。

## 4.0.0 — 2026-12-12

- **Studio Workbench 界面重构**：新增可折叠左侧图标/完整侧边栏（状态持久化）、`Ctrl+K` 全局命令面板快速搜索直达全站功能与页面、全新首页 Hero 启动区与紧凑分类卡片，精简亮/暗工作台配色与无网格结果表格。
- **AI 智能工作台（第 23 页）**：支持本机离线 Ollama / LM Studio 及 OpenAI 兼容 API（BYOK），提供批量文档摘要汇总、结构化信息提表（Excel）、智能重命名（支持预览与撤销）、智能文件分类归档、批量翻译/润色与自然语言助手（含离线关键词兜底）；启动默认零联网，支持“仅本次会话保存 Key”。
- **本地离线 OCR**：集成轻量 `rapidocr-onnxruntime`，在「格式转换」新增扫描 PDF / 图片离线识别输出为 TXT 与 Word，AI 工作台读取图片与扫描件时亦自动启用本地 OCR，全程无需联网。
- **18+ 项高频离线批量功能补全**：
  - 补齐既有的 Excel 图片提取、PDF 转灰度、PPT 指定页码删除入口。
  - 新增 Word / Excel / 文本正则脱敏打码、Word 表格批量提取到 Excel、Word 按标题拆分与字数统计、Excel 表格美化排版与纵向合并（同结构单 Sheet）。
  - 新增 PDF 自定义页序重排、PDF 书签目录提取、图片按目标 KB 体积压缩与智能去白边/纯色边框、文本实体提取与行级排序/筛选/前后缀拼接。
  - 新增重命名大小写转换与非法字符清洗（修复 Windows 仅改大小写重命名自冲突）、目录平铺汇总与双文件夹差异比对。
- **测试体系升级**：新增 `test_v40.py` 自动化校验离线 OCR、全部新增功能、AI 引擎本地配置/离线兜底/纯离线无网审计，并纳入本地 17 组全量验证与 Windows CI 14 组检查。

## 3.4.3 — 2026-12-01

- 首页工具卡片新增所属分类徽标、整卡点击进入与紧凑布局，并将分类筛选升级为快捷标签条。
- 左侧深色导航栏新增分组标题并修复滚动条浅色突兀问题，选中项图标自动切白；顶栏新增可点击搜索、统一替换直达与亮/暗主题一键切换。
- 功能页合并「输出目录」输入框与选择按钮为同行，增加一键清空已选文件、文件区拖放高亮、预览弹窗「确认并开始处理」直达按钮，并将结果状态筛选（全部/成功/失败/跳过）移至结果区上方。
- 补齐 `Ctrl+Enter` 快捷执行支持，消除界面 Emoji 在部分 Windows 字体下的方框渲染。
- 统一替换页优化初始引导与「预览 → 执行」主按钮焦点切换，规则表增加行内删除按钮与可拖拽上下分栏。
- 全局设置页外观区升级为卡片布局并新增可视化强调色色块点选，收口提示条与结果横幅样式至全局语义 QSS。

## 3.4.2 — 2026-11-09

- 修复统一替换把 Word 文本框与外部段落拼接匹配、文本框内容重复替换的问题。
- 修复多节 Word 文档共享页眉、页脚被反复替换的问题。
- 修复短 GBK 文本被误识别为 UTF-8，以及 UTF-32 BOM 识别和统一替换字节序保留问题。
- 文件时间修改现在记录精确撤销信息；非法日期会跳过，文件操作失败会明确报告，部分成功仍能撤销。
- 修复文本按行拆分后，流水线只继续处理最后一个输出文件的问题。
- 补充缺陷回归和界面流程验证，纳入本机完整测试与 Windows CI。

## 3.4.1 — 2026-11-02

- 修复英文 Windows / GitHub Runner 使用 cp1252 输出编码时，中文打包日志导致构建中断的问题。
- 统一构建进程为 UTF-8，并提供逐对象核对的 GitHub API 上传备用方式。
- 继续保留 v3.4.0 的全部功能。

## 3.4.0 — 2026-11-02 开源发布

以 2026-10-30 完成的 v3.4.0 为首个公开版本，补充 AGPL-3.0 许可、依赖说明、构建与 GitHub 发布流程。

- 备份集中到原文件旁的“备份”目录，每次保留独立版本，支持整理旧备份。
- 退出时提供保留备份、清理本次备份和返回软件三种选择。
- 统一替换支持多组规则，处理文档内容、文件名和文件夹名，并提供预览、取消和撤销。
- 保留 v3.3.0 的圆润界面、收藏布局修复和既有文件处理功能。

## 3.3.0 — 2026-10-30

- 重做首页、收藏卡片和导航，调整小窗口、长标题及大字号显示。
- 修复收藏区域显示不全、流水线参数对话框、批注清理和文件夹改名等问题。

## 3.2.0 — 2026-10-29

- 优化界面、文档格式保留、合并与流水线任务。
- 改善备份撤销、安装回滚与依赖打包。
