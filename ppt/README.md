# PowerPoint Web 离线逆向对照引擎（`ms-office/ppt`）

将本地 `.pptx` / `.ppt` 演示文稿经由本地 4 级级联解析（`Theme -> SlideMaster -> SlideLayout -> Slide`）与图元/样式展平，导出为 PowerPoint Web 离线排版与矢量渲染模型（`ppt-web-layout-model/1`），在本地 Node.js (≥ 24) + WASI 环境中以**模块化强类型 TypeScript** 驱动原版官方文字排版引擎 **`textlayout_opt.wasm`** 与矢量几何/表格/图表管线，完整还原 PowerPoint Web 的 **193 种 OARTSPT 形状求值、原生 DirectWrite 文本排版、2 层表格求解、SmartArt 展平、`Gc2Chart` 矢量图表播放、双层命中测试及单形状增量编辑**。

## 目录结构

| 路径 | 对应原模块 / 职责 | 说明 |
| --- | --- | --- |
| `wasm/textlayout_opt.wasm` | 原版 `textlayout_opt.wasm` (`8,181,606` B) | 内置 DirectWrite (`dwrite10`)、HarfBuzz 塑形与 Emscripten TextLayout 内核（启动校验 SHA-256）。 |
| `wasm/textlayout.data` | Emscripten VFS 数据包 (`4,036,918` B) | 内置 `.nlp`/`.nls` 语言区域与断行/文本映射数据。 |
| `wasm/textlayout.wordbreak.data` | CJK 断行词典 (`247,046` B) | 中文/日文分词与断行词库。 |
| `wasm/manifest.json` | 资产版本清单 | 记录客户端构建版本 `20261209.12`、CDN 路由与 SHA-256 摘要。 |
| `docs/` | 逆向规格与实测报告 | `PowerPoint-Web-Architecture-Spec.zh-CN.md` 与 `PowerPoint-Web-Live-Validation.zh-CN.md`。 |
| `export_pptx_model.dart` | 本地前端解析 + SDK 基准 | 基于主仓库 `office_presentation`、`drawingml`、`text_layout` 公开 API 解析 `.pptx`/`.ppt`，导出 `ppt-web-layout-model/1` 并运行原生 SDK 排版计时对照。 |
| `ts/model-schema.ts` | 文档模型契约与 `ShapeTextProjection` | 定义 `ppt-web-layout-model/1` 强类型接口、双层 CP 投影 (`projectShapeText`)、命中反查及段落区间替换。 |
| `ts/font-manager.ts` | 字体资源解析与家族映射 | 提取内嵌字体（经 `EmbeddedFontDecoder` 解混淆）与宿主本地字体，映射中英文字体族并避免 Wasm 堆溢出与 `.notdef`。 |
| `ts/preset-geometries.ts` | 193 种 OARTSPT (`0..192`) + 自定义几何 | 提取自 `ppteditds` 与 `svgshape` 的全量预设几何字节码表及 `compileCustomGeometry`。 |
| `ts/shape-geometry.ts` | `core3.js [88392]` 几何虚拟机 | 完整实现 22 种向导公式字节码（opcodes `0..21`）、椭圆弧三次贝塞尔细分、翻转/旋转内切 `textRect`、`fillMode 0..5`、虚线与箭头。 |
| `ts/text-wasm-engine.ts` | `textlayout_opt.wasm` 宿主适配器 | 独立 WASI/MEMFS 桥接、`GetLineBreaksProxy` (UTF-8)、`GetShapeBuilderTextDetailsProxy` (UTF-16LE)、4096-EM 字形轮廓、多段项目符号与 `normAutofit`。 |
| `ts/table-layout.ts` | `core3.js [29554]` & `TablePresenter` | 实现 `370840` EMU 零行高回退、`P = frameWidthEmu / sum(columns)` 拉伸、合并格 Row-major 行高扩展及 2 层分离渲染。 |
| `ts/chart-player.ts` | `ppteditds.gc2chart.js` | `FormatStack`、`GeometryOperation 0..8`、`MasterBegin(100)/MasterEnd(101)/Instance2D(102)`、`LinesText` 纯 TypeScript SVG 播放器。 |
| `ts/slide-composer.ts` | 幻灯片合成、命中与增量编辑 | 组织每页形状/表格/图表/SmartArt 排版、文字与表格双向命中测试及单形状增量编辑等价校验。 |
| `ts/svg-renderer.ts` | 高保真矢量 SVG 渲染器 | 将图形、裁剪位图、阴影滤镜、渐变、2 层表格、`Gc2Chart` 与 Wasm 贝塞尔字形输出为独立 SVG。 |
| `ts/cli.ts` & `package.json` | 命令行驱动 | Node.js (≥ 24) 原生 TypeScript 运行入口（零外部 npm 依赖），默认自动加载 `../wasm`。 |
| `compare_pptx.py` | 批量双引擎验收脚本 | 串联 `export_pptx_model.dart` 与 `ts/cli.ts`，输出 **CSOfficeSDK vs PowerPoint Web** 计时、命中与增量等价报告。 |

## 快速运行（在 `csofficesdk` 根目录执行）

```bash
# 1. 批量运行 CSOfficeSDK vs PowerPoint Web 双引擎对照、命中校验、增量等价性与 SVG 渲染
python3 ms-office/ppt/compare_pptx.py \
  --inputs \
    "testdata/office-samples/corpora/presentation/pptx/layouts/office/pptx/工作汇报 3.pptx" \
    "testdata/office-samples/corpora/presentation/pptx/tables/office/pptx/AddAgendaSlide_GroundTruthA.pptx" \
    "testdata/office-samples/corpora/presentation/pptx/charts/office/pptx/PieChart_GroundTruthA.pptx" \
  --rounds 3 \
  --verify-hit-test \
  --test-edit \
  --render-dir build/ppt_web_svg

# 2. 导出单文件模型 JSON 后直接运行 TypeScript + Wasm 引擎
dart run ms-office/ppt/export_pptx_model.dart \
  --input "testdata/office-samples/corpora/presentation/pptx/layouts/office/pptx/演示文稿1.pptx" \
  --out build/ppt_model.json \
  --embed-images \
  --render-charts

node ms-office/ppt/ts/cli.ts \
  --input build/ppt_model.json \
  --out build/ppt_web_out.json \
  --rounds 3 \
  --verify-hit-test \
  --test-edit \
  --render-dir build/ppt_svg
```
