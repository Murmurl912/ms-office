# MS Office 逆向对照引擎子仓库（`ms-office`）

本仓库作为 `csofficesdk` 的独立研发对照 Git 子模块（**不参与 SDK 生产构建、示例应用或正式宿主产物打包**），存放 Microsoft Office Web 排版、分页与渲染内核的去混淆 TypeScript 还原实现及配套 Wasm 二进制资产，用于与 CSOfficeSDK 进行算法白盒对拍与同环境性能评测。

## 目录划分

| 目录 | 说明 |
| --- | --- |
| `word/` | **Word Web 离线排版、断行、增量分页、点选命中与高保真矢量 SVG 渲染引擎**（内置 `wasm/line-core.wasm` 与 `wasm/page-core.wasm`，详见 [`word/README.md`](word/README.md)）。 |
| `excel/` *(预留)* | 预留后续 Excel Web 计算/网格排版逆向对照模块。 |
| `ppt/` | **PowerPoint Web 离线排版、几何求值、表格/图表与矢量 SVG 渲染引擎**（内置 `wasm/textlayout_opt.wasm`、`textlayout.data` 与 `textlayout.wordbreak.data`，详见 [`ppt/README.md`](ppt/README.md)）。 |

## 快速使用（从 `csofficesdk` 根目录）

```bash
# Word Web 双执行器对照评测
python3 ms-office/word/compare_docx.py \
  "testdata/office-samples/word-edit-samples" \
  --executor both \
  --render-svg \
  --verify-hit-test \
  --test-incremental \
  --out-dir build/word_web_compare

# PowerPoint Web 双引擎对照评测（.pptx / .ppt）
python3 ms-office/ppt/compare_pptx.py \
  --inputs "testdata/office-samples/corpora/presentation/pptx/layouts/office/pptx/工作汇报 3.pptx" \
  --rounds 3 \
  --verify-hit-test \
  --test-edit \
  --render-dir build/ppt_web_svg
```
