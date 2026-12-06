# ChopShop 一键修车 GUI 版

> 一个没有编程经验的专利代理师，用 AI 辅助搭出来的**案件文档流水线调度器**。
> 把一堆 PDF / Word / Markdown 拖进黑框，它按类型自动分发到拆解、排序、清洗、转换各条流水线上。

界面叫 **ChopShop Pipeline V3.0 (vLLM 集成)**，九个按钮，一个拖拽区。

---

## 它能干什么

| 功能 | 说明 |
|---|---|
| **一键扫描并智能路由** | 把文件拖进日志框，按扩展名自动分发：PDF/PPT → 拆解；DOCX → 按文件名判断是扒皮还是固化；MD → 转 DOCX，需要时再清洗排版 |
| **PDF/PPT 拆解** | MinerU + CUDA（没有 CUDA 自动降级 CPU 版），输出 MD 与图 |
| **OA 排序** | 拆解出的 MD 按阅读顺序排（审查意见、对比文件各归各位） |
| **MD 转 DOCX** | Markdown 还原成带排版的 Word |
| **Word 扒皮** | DOCX 反向提取正文（pandoc 反解析） |
| **Word 固化** | 把带修订痕迹的反馈件固化成干净稿 |
| **Word 标号** | 给 Word 加标号 |
| **Word 清洗排版** | 清掉说明书 / 审查意见里的排版噪声 |
| **vLLM 服务控制** | 启动 / 停止 / 刷新（WSL2 里跑 vLLM） |

## 几个设计上的小心思

这些不是随便加的，是跑了很多遍之后长出来的：

- **`0_0` 这个名字**：转换 staging 目录。文件列表按名字排序时 `0` 开头排最前面，一眼就能找到；而且它长得像个表情包。不是随手起的，别改成 `stage`、`tmp`。
- **连招**：拖进来的 PDF 里如果有「驳回决定 / 审查意见 / 复审通知」，**而且总数 ≥ 3**，跑完会自动挂上 `OA 排序`。不用你点。
- **vLLM 借了会还**：有重任务需要它时自动启动；如果这次是它自己启动的，队列跑完自动关掉。如果本来就开着，不碰。
- **忽略两类文件**：`~$` 开头的 Word 锁文件、`_washed` 结尾的中间产物——防止重复处理。
- **关掉 QuickEdit**：控制台默认开了快速编辑，一选中文字进程就卡死。启动子进程前先把它关掉。
- **Word 按名字猜意图**：`反馈|回复|修订|修改|批注` → 固化；`第一稿|第1稿|初稿` → 标记；其余 → 扒皮。

## 依赖（不是一个开箱即用的工具）

这是一个**本地工作流**，别人拿到需要自己配环境：

| 依赖 | 用途 |
|---|---|
| Windows + PowerShell 5.1+ | 运行环境 |
| WSL2 + vLLM | MinerU 的模型服务（`http://127.0.0.1:8000`） |
| Miniconda + `mineru_win` 环境 | MinerU 本体 |
| CUDA GPU（可选） | 有就走 `PDF_PPTfor拆解CUDA版.ps1`，没有自动降级 CPU 版 |
| [pandoc](https://pandoc.org/) | Word ↔ Markdown、公式转换。**仓库里不含 pandoc.exe**，请自行安装并加进 PATH |
| Microsoft Word（COM） | DOCX 处理几件套需要 |

## 快速开始

1. 装好上面的依赖，`pandoc.exe` 放 PATH 或改脚本里的候选路径。
2. 改三处配置（都在各自文件顶部，有注释）：
   - `Tools\PDF_PPTfor拆解CUDA版.ps1`：`$PythonHook`（pysitehook 目录，没有就留空）
   - `Tools\PDF_PPTfor拆解CUDA版.ps1`：`$VllmScript`（WSL 里启动 vLLM 的脚本）
   - `ChopShop_一键修车GUI版V3.ps1`：`$script:VllmScript`（同上）
3. 双击 `ChopShop_一键修车GUI版V3.ps1`（或右键用 PowerShell 运行）。
4. 把文件拖进黑框，或者用下面那排按钮。

## 命令行（无界面）

GUI 之外还有一条无人值守的路：`Convert-CasePdfs.ps1 -CaseDir "<案件路径>"`（不在本仓库，是工作流的一部分）。它会用同一套 `Tools\`，带排队锁，可以挂到批处理里跑。

## 目录

```
ChopShop_一键修车GUI版V3.ps1   调度界面（531 行）
Tools\
  PDF_PPTfor拆解CUDA版.ps1     MinerU 拆解（主版本）
  PDF_PPTfor拆解CUDA版 - 4070ti.ps1
  PDF_PPTfor拆解CUDA版 - 先转成图片.ps1
  Resolve-MinerUGpu.ps1        选 GPU / 等 vLLM 就绪
  MD排序.ps1                   MD 按阅读顺序排
  MD修复.ps1                   MD 修补
  MDtoDOCX.ps1                 MD → DOCX
  DOCXfor扒皮.ps1              DOCX 提取正文
  DOCXfor标记.ps1              DOCX 加标号
  DOCXfor固化.ps1              DOCX 固化修订
  DOCXfor清洗SP&OA.ps1         说明书 / 审查意见排版清洗
  AutoSplit-FTO.ps1            FTO 场用拆分
  双击解锁PowerShell运行权限.bat
```

## 许可

MIT（`LICENSE`）。`Tools\` 里的脚本是本项目原创；调用的 [pandoc](https://pandoc.org/) 遵循 GPL v2，自行安装、不在本仓库分发。

## 来历

它起于一句「文件格式太杂，每次都要手工转」。写的时候没有开发经验，是 Gemini 写、人跑、人肉质检反馈，一段一段磨出来的。`MD排序.ps1` 的版本号到了 `v8.7`。

如果你的环境跟作者差得远，大概率跑不起来——这不是代码问题，是它长在某台具体的机器上。但「把零散脚本收成一个有界面、有路由、有连招的工作台」这个思路，是可以搬走的。
