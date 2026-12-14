# PowerPoint Web 实测：插入、编辑、命中、保存

2026-12-14，微软 PowerPoint 网页编辑器、实际 OneDrive 保存。从两个独立合成测试稿操作、等待保存并从 OneDrive 下载。结果与以前的固定 JS 测试分开：旧包 core3 为 b533abcc…；本次在页面 DOM 中见到 core3 0cb650a7…，另有 64344e20…；文字桥 09b8b5c0…（其出现不能证明调用了本地实例）。本记录分开报告浏览器内实际操作和 PPTX 持久化，不把 XML 当内存图。

## 一、同一份实际插入和编辑的三页 PPTX

样本：[PptWeb-Live-Edit-Probe-20261214.pptx](live/PptWeb-Live-Edit-Probe-20261214.pptx)。不是在 Python 里生成的 Office 替代样本，形状、图像、表格和 SmartArt 都是通过实际网页工具栏插入。

| 实际动作 | 浏览器观测 | 保存后的 PowerPoint 文件 |
|---|---|---|
| 标题版式改空白，随后新增页 | 无标题/副标题提示框，插入时明确成为 3 页 | 三页各自引用同一个 slideLayout7 part；不是经文字排版生成三页 |
| 圆角矩形插入、改填充、双击改文字 | 原填充 #156082 → #e97132，出现独立 contenteditable 并提交中英文 | shape ID 4、preset roundRect、文本 `RECT office ffi 中文`，不是形状图片 |
| 椭圆插入并移动 | CSS 位置约 (667,295)→(717,329)，宽高约 179×119 px 不变 | 独立 shape ID 5、preset ellipse、自己的持久化 transform |
| 右块箭头、等腰三角形、旋转三角形、多选组合 | 右箭头和右旋 90° 的三角形可选；组合命令启用并应用。组合后的 AX 播报计数有误，不作最终证据 | `grpSp` ID 10，拥有 rightArrow #6、triangle #7，三角形 rot=5,400,000 / 60,000° |
| 肘形连接线 | 实际画出折线；拖椭圆时没有随动 | 是 `cxnSp` + bentConnector3，但本例没把端点写成 shape 连接引用。通过的是插入，不是吸附/自动路由 |
| 库存照片插入、等比缩放、拖动、裁剪 | SVG 的独立图像引用；选中即出现 Picture 工具、白色变换手柄，裁剪模式改裁剪框。原视图约 452×585 → 243×314 px，最后裁剪框宽约 208 px | `pic` #9 → slide owner 上的 image 关系 → JPEG media；自身 xfrm，`srcRect l=13944`，不能理解成把裁剪后的画面拍在页上 |
| 自制四象限 PNG 从剪贴板插入、缩放 | 第二页生成独立 Picture；从小图拖手柄放大 | `pic` #2 → 单独的 `image2.png` 96×52；保存尺寸和图片像素不同 |
| 插入表格、双击 A1 输入 | 真实 HTML 2×2 格，A1 进入编辑；其余 3 个格仍空 | 单独 table graphicFrame，A1 有 `CELL A1 表格`，没有把表格降为图片 |
| 插入 Basic Process SmartArt、编辑第一节点 | 额外文本面板输入后，视图能读到 `流程 A` | 独立 graphicFrame；关系分别指到 diagram data、layout、quickStyle、colors，并保留 drawing part，语义数据有该文本 |
| 插入单独文本框、缩窄、撤销 | 325→220 CSS px，3→4 个行 Y；页数没变。撤销回到 325；这条 Ctrl+Y 测试没有确认重做成功 | 下载版本保留撤销后的宽度与一份完整文字，没有按显示行拆段 |

`This Device` 入口点击后出现 `input[type=file]`（accept 有 PNG、JPEG 等），本次在嵌入的编辑器里文件选择器事件两次超时，**不把剪贴板成功算作本机文件选择器通过**。OneDrive 顶层的文件选择器则成功上传了下节的合成图表 PPTX。两者是不同的入口。

## 二、图表：新增路径和普通内嵌是两件事

1. **新增簇状柱形图**：本会话 Insert → Chart 的类别菜单确实可点，不是截图推测。实际点击后先产生 “Inserting Chart...”，随后失败于 “Unable to create Excel / The linked Excel workbook for the chart could not be created.” 未生成图表。因此，之前“网页版没有插入入口”的说法不适用于此会话，更准确的是此构建向用户暴露了**链接 Excel 工作簿**的路径，但这次工作簿创建失败。
2. **普通已嵌入线图**：上传无内嵌预览图的 chart-roundtrip-input.pptx，实际网页版可见并可像对象一样选中，辅助功能反馈 “Chart, Line with Markers”；右键没有 Edit Data。观测到这一个图表对象对应一张 PNG，从 PNG 文件头直接读出 548×324。不是全页截图，也未从此推断所有 PPT 图表都走 PNG，或本次 PNG 的生成端。
3. **真实保存往返**：只在另一文本框把 EDIT_BEFORE 改成 EDIT_AFTER；确认“Last saved”，下载 [chart-roundtrip-web-saved.pptx](live/chart-roundtrip-web-saved.pptx)。关系链仍是 slide part → ChartML part → embedded XLSX。同一 XLSX **SHA-256 完全相同**；系列公式、点缓存 `[(0,7),(1,19),(3,14),(4,0)]`、C 的缺席、D 的 diamond（idx 3，size 14）、gap 模式、数值轴范围 -5…20 与 major 5 都一致。**ChartML 被重写**：严格审计非等价（见 `chart-roundtrip-audit.json`）。检查发现数字表示变化 20.0→20，轴 materialize `numFmt`、`crossBetween`，点补 `bubble3D=0` 和扩展 ID，完整 XML 另含默认/元数据新增。对比脚本只对上述测试字段归一化，不据此宣布所有 XML 属性都视觉等价。
4. 此实测证明网页编辑别的对象时仍能保存本例真实嵌入图表及工作簿；**不能**用导出重写反推是浏览器自己反序列化并持有一份可编辑的 ChartML，不能把工作簿仍相同推导为原图表 part 整体按原字节透传。

## 三、Wasm 和下一步边界

本次在这一真实编辑会话追到了公开 JS/场景显示和实际可见结果，未取得这次会话的原生文字 `.wasm` 及字典，也没截获真实 Wasm 调用和回包。文字块改宽后发生局部重排是本次实测；**这次局部重排是否走 PPT Wasm**尚未证实。原 `run-offline.sh` 的 mock reply replay 仍按旧哈希固定运行，不会冒充本次线上构建。

要复核本次下载物，无需再次联网：

```sh
python3 live/verify-live.py
python3 probes/package-audit.py fixtures/chart-roundtrip-input.pptx live/chart-roundtrip-web-saved.pptx
```

第二条按 XML 和 workbook 细项严格比较，应返回 **exit 2**；这不是数据消失。第一条检查 native saved shapes、图片、表格、SmartArt、工作簿及归一化的图表数据，应返回 **exit 0**。两条输出都已附在 `live/`。
