# Word Web 离线逆向对照引擎（`ms-office/word`）

将本地 `.docx` / `.doc` 文档直接解析并决议为 Microsoft Word Web 排版、交互与渲染真正消费的精简模型（`word-web-layout-model/2`），在本地 Node.js + WASI 环境中以**模块化强类型 TypeScript** 驱动内置的原版双 Wasm 内核（`wasm/line-core.wasm` + `wasm/page-core.wasm`），完整还原 Word Web 的**双分页执行器（WLAD 原生页引擎 + JS 全特性页执行器）、行断行引擎桥接、增量视窗调度器、双向点选命中测试与高保真矢量 SVG 渲染器**。

## 目录结构

| 路径 | 对应原混淆模块 | 职责 |
| --- | --- | --- |
| `wasm/line-core.wasm` | `linelayout-corewithmemory.wasm` | 原版行内断行、BiDi、OpenType 塑形、`DisplayLine`、字形三次贝塞尔轮廓提取与 `queryLinePoint`/`queryLineCp` 内核（启动时强制校验 SHA-256）。 |
| `wasm/page-core.wasm` | `linelayout-core-justpagelayout.wasm` | 原版 WLAD 页排版状态机与 `FEqPageBreakRecord` 断点等价判定内核（启动时强制校验 SHA-256）。 |
| `wasm/manifest.json` | 资产版本清单 | 记录原始构建路由与 SHA-256 摘要。 |
| `fixture/DejaVuSans.ttf` | 开源兜底字体 | 未指定外部 `--fonts-dir` 时自动启用的开源兜底字体夹具。 |
| `docs/` | 逆向规范文档 | `Word-Web-Full-Architecture-Spec.zh-CN.md` 与 `Word-Web-Pagination-Deep-Dive.zh-CN.md`。 |
| `export_docx_model.dart` | 本地前端解析替代 Box4 | 基于主仓库 `package:office_word/office_word.dart` 公开解码与 7 层样式级联导出 `word-web-layout-model/2` JSON，并在同一字体作用域内运行 SDK `WordLayoutEngine` 输出基准耗时。 |
| `ts/model-schema.ts` | Box4 读取视图 + `PlacedBox` 树 | 定义 `word-web-layout-model/2` 强类型接口、统一 `PlacedBox` 几何盒树（`kind = 0..13`）、`DocumentTreeIndex`（含三槽页眉页脚跨节继承、编号格式化与在线编辑）及 `PageExecutorAdapter` 契约。 |
| `ts/binary-codec.ts` | `Mzb` / `Lzb` (`0x485099fc` ABI) | 小端二进制读写器与 SHA-256 Wasm 加载器。 |
| `ts/font-manager.ts` | `MIc` / `Wjc` 字体目录 | 解析 TTF/OTF/TTC `OS/2` 表，支持字体清单、中日韩/公文字体双向别名及 DOCX 内嵌解混淆 SFNT 字体。 |
| `ts/line-engine.ts` | `Pdd`/`Qdd`/`Ped`/`IEi`/`S7b`/`T7b` | 封装 `line-core.wasm`：开启生产 `LSPlus` 特性门控，支持动态域替换、行度量缓存、`Ped` 浮动切口、`DisplayLine` 字形轮廓提取及点选/光标包围盒反查。 |
| `ts/wlad-executor.ts` | `wlad.js` (67 行全量) | 纯 TypeScript 重写 WLAD 21 个 LCM 内容读取桥、`Pak`/`qik` 满列网格映射、断点快照、`ReportParaInval` 与后缀接回。 |
| `ts/js-page-executor.ts` | `main.js` (`KL`/`Noi`/`sPb`/`W6b`/`A6b`/`lTg`/`oQb`) | 纯 TypeScript 重写 Word Web 全特性 JS 页执行器：`KL` 子盒记忆化、三槽页眉页脚、16px 二分脚注协商、连续分节、16px 指数+二分平衡分栏、`keepWithNext` 回滚、孤行寡行及双遍跨页合并表格。 |
| `ts/pagination-driver.ts` | `main.js` (`Sic` / `Sic.jJe`) | 统一增量与视窗调度器：支持 `NUMPAGES` 双遍收敛、`formatActiveWindow` 前台视窗分页、`formatIdleSlice` 后台切片续排与编辑后前缀复用 + 后缀 O(1) 接回。 |
| `ts/svg-renderer.ts` | Canvas/WebGL 渲染管线等价实现 | 高保真矢量 SVG 渲染器：底层浮动图形、段落底纹与边框、MS-OI29500 共享表格边框、页边行号、字符高亮、三次贝塞尔字形轮廓、矢量形状/图表及递归承载文本框。 |
| `ts/cli.ts` & `engine_runner.mjs` | 命令行驱动 | Node.js (≥ 24) 原生 TypeScript CLI，默认自动加载 `./wasm` 内置双 Wasm 内核。 |
| `compare_docx.py` | 批量评测入口 | 自动编译 `export_docx_model.dart` 为 Dart AOT 可执行文件，零配置批量运行 **CSOfficeSDK vs Word Web (WLAD & JS)** 对照。 |

## 快速运行（在 `csofficesdk` 根目录执行，无需手动传 `--assets-dir`）

```bash
# 1. 一键批量运行双执行器（WLAD + JS）对照、点选回归、增量重排等价校验与逐页矢量 SVG 渲染
python3 ms-office/word/compare_docx.py \
  "testdata/office-samples/word-edit-samples" \
  --executor both \
  --render-svg \
  --verify-hit-test \
  --test-incremental \
  --out-dir build/word_web_compare

# 2. 单独对导出的模型 JSON 运行内置 Wasm + TypeScript 引擎
node ms-office/word/ts/cli.ts \
  --model build/word_web_compare/cases/01_sample/model.json \
  --fonts-dir benchmark/assets/office_fonts_internal \
  --executor both \
  --window-pages 2 \
  --verify-hit-test \
  --test-incremental \
  --svg-dir build/word_web_compare/cases/01_sample/svg
```
