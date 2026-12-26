# 青雁批量工具箱 · QingYanToolbox

面向 Windows 的免费、离线优先文件批量处理工具。当前版本 **v5.14.0**，提供 23 个页面和 210 个操作入口。

采用「青瓷工坊（Porcelain & Ink Atelier）」全页面设计体系重塑桌面界面与安装向导，内置 DPAPI 凭据加密、隔离超时/路径白名单 AI 沙箱、**Zip Slip 与 XXE 严格防护**、**全链路原子写盘与并发防撞输出路径**、**大文件流式预览限流**、**Office COM 转换/打印批内复用**、**扫描件离线 OCR 还原 Excel 表格与版面还原 Word（含可选 AI 视觉模式）及双层可搜索 PDF**、**PDF 可视化页面编排 · 书签目录/奇偶双面合并 · 自定义页段/目录/大小拆分 · 强力压缩 · 动态页码 · 单页盖章 · 永久物理涂黑脱敏**、**批量打印高清渲染、所见即所得内容预览与队列调序/旋转/导出 PDF**、**Windows 11 风格自动加粗全局滚动条（平时 3px 纤细、悬停平滑展开）与表单滚轮防劫持**、**滚动诊断日志**、**HKCU 右键菜单与完整 CLI 参数**（`--help` / `--version` / `--list-pipelines` / `--pipeline`）以及全模块化页面与引擎架构（支持本地 Ollama / LM Studio、7 大国内网页 AI 免 Key 反代桥接或自备 API Key，默认零联网）。

## 下载与运行

在 [Releases 下载最新版](https://github.com/dissableq/QingYanToolbox/releases/latest)：

- `QingYanToolbox-版本号-setup.exe`：Windows 安装包。
- `QingYanToolbox-版本号-windows-x64.zip`：免安装版，完整解压后运行“青雁批量工具箱.exe”，保留 `_internal` 目录。
- `QingYanToolbox-版本号-source.zip`：对应版本的源码。
- `SHA256SUMS.txt`：上述文件的 SHA-256 校验值。

支持 Windows 10/11 64 位。软件未进行商业代码签名，Windows 可能显示发布者未知。

## 主要功能

| 分类 | 功能示例 |
| --- | --- |
| Word / Excel / PPT | 替换内容、脱敏打码、提取表格/字数统计、美化与纵向合并、提取图片、清理空白和批注、页眉页脚、合并与拆分 |
| PDF | 可视化缩略图拖拽重排/点击删页/插空白页/**在指定页前/后插入合并 PDF**、**可视化删除/插入/拆分操作预览弹窗**、书签目录合并、双面奇偶交叉合并、页段/书签/目标体积拆分、大图强力压缩、动态页码与单页盖章签名、物理涂黑脱敏、转图片防复制、批注表单清理、加密解密与水印裁剪 |
| 离线 OCR 与格式转换 | RapidOCR 扫描件/图片还原 **Excel 表格（含合并格/无线表/跨页合并）**、**版面还原 Word**、**双层可搜索 PDF** 与 TXT（含自动纠偏去灰及可选 AI 视觉高精度模式）；Office/PDF/文档互转与扫描件自动 OCR 兜底 |
| 图片与文本 | 格式与编码转换、指定大小 KB 压缩、纯色去白边、实体提取、行级排序/去重/筛选/前后缀、文本脱敏 |
| 文件整理与重命名 | 大小写与非法字符批量规范化、平铺目录、双文件夹差异比对、分类、去重、哈希清单导出 |
| 批量打印与排版 | 横竖方向、A3–A5/B5/Letter 纸张、**单/多文件 1–9 合 1 拼版**、**所见即所得内容预览 · 文件调序/90°旋转/导出 PDF**、裁剪线与格底文件名、双面/黑白/页码奇偶与 300–600 DPI 高清打印 |
| 扩展办公工具中心 | 后台异步防卡顿执行，集成 Excel 两表差异对账/多表智能合并、身份证 1:1/多票据 A4 拼版、发票离线台账与可撤销重命名、PDF 电子印章/扫描件去红章与去阴影漂白、文件夹自动监控、保格式 Word+Excel 批量套打、中文 ZIP 安全解压与带书签 PDF 合并（支持 `Ctrl+K` 直达与拖拽输入） |
| AI 智能工作台 | 拖入文件并直接输入大白话需求，AI 实时流式规划、编排工具箱或安全沙箱脚本直出最终文件，支持**结果即时预览与多轮连续微调**、**7 大国内网页 AI 免 Key 反代桥接**、**模型列表拉取**、**自定义需求模板增删管理**与**执行报告导出**（出错自愈，默认不动原文件） |
| 统一替换与恢复 | 多组规则同步修改内容与名称、任务流水线、参数方案、收藏、台账、备份管理、取消与撤销、**按需检查更新（自动切换直连 / 国内公益 GitHub 加速并校验 SHA-256）** |

## 统一替换与备份

选择目标文件夹，勾选要处理的内容、文件名和文件夹名，填写一组或多组规则，先预览再执行。可递归处理子文件夹，支持规则导入导出、取消和撤销。

原地修改前，备份保存到原文件旁的“备份”目录，每次保存独立版本。退出时可选择保留备份、清理本次备份或返回软件。清理后无法再通过已删除的备份恢复原文件内容。

内容替换支持现代 Word、Excel、PPT 和常见文本格式；PDF、图片及旧版 Office 文件在统一替换中仅处理名称。规则区分大小写，按顺序执行，Excel 公式保持不变。详见[使用说明](docs/usage.md)。

Office 保真转换需要本机安装 Office/WPS。PDF 转 PPT 以页面图片为主；图片与扫描 PDF 的文字识别已内置本地离线 RapidOCR 引擎，无需联网。复杂文档和真实打印设备请使用对应样例验证。

AI 智能工作台默认零联网，仅在用户主动点击「测试连接」或执行 AI 任务时向配置的接口（支持纯本地 Ollama / LM Studio 或自带 API Key，瞬时限流/超时支持指数退避重试）发送请求；默认勾选「仅本次会话保存 Key」，取消勾选长期保存时使用当前用户 Windows DPAPI 加密落盘；沙箱脚本在独立子进程中受读/写路径白名单与超时保护执行。

## 从源码运行

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python main.py
# 查看命令行帮助、版本或已保存流水线清单：
# python main.py --help
# python main.py --version
# python main.py --list-pipelines
# 命令行无界面执行已保存流水线示例：
# python main.py --pipeline 合同整理 --input C:\docs --out C:\out
```

推荐 Python 3.13。收藏、方案和任务台账保存在 `%APPDATA%/QingYanBatchToolbox`。

## 验证和构建

```powershell
python verify.py
python -m pip install -r requirements-build.txt
python scripts/release.py check
python scripts/release.py build
```

完整测试共 23 组，需要 Windows、本机 Office 和“Microsoft Print to PDF”。GitHub Actions 运行不依赖 Office 与打印机的 20 组测试；转换、真实设备和完整界面流程仍需本机验证。打包脚本会校验版本、构建程序与安装包、运行打包自检，并生成源码包和校验值。

构建使用正式的中文 `青雁批量工具箱.spec`。它限制构建时的 DLL 搜索路径，避免混入其他软件的运行库。

## 参与与许可

欢迎通过 [Issues](https://github.com/dissableq/QingYanToolbox/issues) 反馈问题。请附版本、复现步骤和经过脱敏的最小样例。

本项目采用 [GNU AGPL v3](LICENSE)。第三方组件保留各自许可证，见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

[更新记录](CHANGELOG.md) · [贡献指南](CONTRIBUTING.md) · [版本发布流程](docs/releasing.md)
