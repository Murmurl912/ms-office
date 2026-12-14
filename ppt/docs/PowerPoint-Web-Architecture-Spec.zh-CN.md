# PowerPoint Web 客户端还原规格：文档模型、布局、绘制与编辑

**实际网页编辑与保存的新版补充见 [LIVE-VALIDATION.zh-CN.md](LIVE-VALIDATION.zh-CN.md)。** 下文中的固定 JS 结果仍按旧版本保留；其图表在线保存未测等段落，由新版补充给出新的证据。

适用范围：Microsoft PowerPoint for the web，2026 年 12 月取得的固定客户端构建及同批次编辑区观察。交给逆向 agent 时，从解压目录的 `README.md` 和本文件开始；不要求访问原聊天，也不使用用户自己的演示文稿。

## 0. 结论、证据等级与读法

- **模型是 JS 里的 Box4 对象图。** 主母版、版式、普通页是共享基类的独立节点；形状、段落、表格、备注有各自身份。普通页的次序与形状次序是两套顺序；母版版式引用、组合所有权、文本范围和资源关系也不能混为一种边。
- **布局的输入已经知道对象在哪一页。** SlideLayout 是设计模板。文字引擎算的是对象或单元格内的行、字符几何和字形；PPT 没有 Word 那样由正文推进来决定页数/页断点的总分页器。文本换行不是拆模型段落，换版式也不是改一个「形状布局」枚举。
- **可画的一页是派生视图。** 对象图、继承资源、局部变换、图元和编辑覆盖层共同决定像素。实测同页同时有 SVG 椭圆、JPEG 图片、按对象的文字 PNG 和文字编辑态 HTML。图表可走另一个 ChartPlayer 向量路径。只拿对象图不能直接画出所有像素。
- **编辑应从稳定的模型对象地址发起。** 两级文本命中把像素变成 shape CP，再映射回段落与段内 CP；局部几何和覆盖层随模型事务、对象版本、资源状态失效。已复跑改版式事务的原方法与失效观察器、文本投影中的替换；没有假装完整复跑编辑持久化或联机合并。
- **不要把支持显示等同于持有完整 OOXML。** Chart 的页上节点和绘制/交互数据已定位；普通嵌入 ChartML 和工作簿是否以可修改对象留在浏览器、Web 保存如何保真，仍需分别验证。

**证据标号**：**R** = 固定微软 JS 原函数可离线执行，注明宿主替身或合成回包；**S** = 固定版源码可读，分支具备不表示当前线上会话启用；**W** = 真实浏览器编辑模式观察；**P** = OOXML 公开规范、输入包或独立读取器对照；**H** = 假设、交付用投影或下一步实验。每章均分开标记。下文可读字段不会冒充编译前类型或服务协议；`schema/ppt-web-model.ts` 是实现/调查合同。

精确定位从 `evidence/source-index.json` 按键查文件、SHA-256、UTF-8 字节偏移、搜索串和邻近 webpack 模块。模块号、属性 ID、偏移、类型码只对这一套固定构建有效。实际用到的公共浏览器脚本在 `assets/`，源索引也有对应公开 CDN 定位。没有捕获与此构建校验匹配的原生 PPT 文本 Wasm 或字典，包里只有官方桥和可跑的宿主/回包对照；不要拿 Word 的两个 Wasm 顶替。

## 1. 总架构和所有权图

```text
输入 PPTX / 服务读取及图更新                           [P/S：导入内部未闭合]
   → PPTGraphSpaceNode / PageManifestNode / 节点图       [S]
      ├─ slideOrder、页尺寸、section、母版目录
      ├─ 主母版、版式、普通页、notes
      └─ 形状树、文本、表格、专有资源引用
   → 某页的数据读取、母版与版式定位                     [R/S]
   → Box4SlideModel + 各对象 adapter                   [S]
      ├─ frame / transform / theme / graphic
      ├─ text: ParagraphNode → TextBody → TextLayout    [R/S/W]
      ├─ table: grid + cells → cell frame + text        [R/S，局部]
      └─ chart: outer graphic → chart presenter payload [R/S]
   → 场景/视图对象 → SVG、HTML、对象位图或其他渲染路径    [W/S]
   → 对象命中 → 字符/数据点命中 → 编辑选区              [W/R/S]
   → 命令/事务 → 语义节点修改 → 失效、重绘、复制/保存     [R/S；复制/保存未闭合]
```

区分四套数据：
1. **包结构**：OPC part 名、owner-local rId、XML ID、未知扩展保真。在 PPTX 内 Slide→Layout→Master、Chart→Workbook 等是文件关系。
2. **客户端模型**：节点 ID、业务 ID、类型、属性、孩子、资源引用。可在没有任何 DOM 的情况下表达「第三页有哪些形状」。
3. **渲染投影**：对象在当前主题、尺寸、继承、比例下实际的坐标、SVG/场景、缓存及绘制顺序。分别追踪 `SlideViewNode`、`MainMasterViewNode`、`ContentMasterViewNode` 的 `srcSlide`，不能把它们当成另外三张已保存的页。
4. **编辑/同步状态**：焦点、文本 anchor/focus、选中形状、拖拽预览、撤销、异步版本、同步修订。这些不是 OOXML 模型内容。

### 1.1 根节点和角色边

**S**：`core3` 88963 注册 `PPTGraphSpaceNode`；75470 有 `GraphSpaceRootReplicator` 与响应解析/跟踪；98483 含 `PresentationReader`、`PageManifestNode`、节点 factory 和 `SlideReader`。不要从名字推断初始 PPTX 原始 XML 进了浏览器。需要从加载消息往下拿到实际事件/实体才能恢复传输格式。

| 语义 | 原生身份/边，固定版 | 发生变化的情形 |
|---|---|---|
| 页清单 | `PageManifestNode`，类型 393271；正常顺序读取遍历角色 2 后取每页 `Kb`；客户端也有 slideOrder 缓存 | 重排改变位置，不等于新建 slide ID |
| 普通页 | `SlideNode` 393227，`SlideBaseNode` 子类；`sid,cid,mainMasterId,contentMasterId,isHidden` getter | 切换版式不换页本身；隐藏不等于删除 |
| 主母版 | `MainMasterNode` 393331，slideType 2；主母版列表有角色 48 的读路径 | 多个布局、多个页共享 |
| 版式 | `ContentMasterNode` 393330，slideType 3；从角色 47 枚举，按 `mainMasterId` 归组 | 与普通页分开保留，不能由索引号替代引用 |
| Section | `PptSectionNode` 393327，`sectionId/title/slideIds`，85178 | 组织页序，不是母版或页内层 |
| Notes | `NotesNode` 393326；98483 的 slide reader 有独立 notes 访问路径与文本编辑 | 不是摆在幻灯片上并参与普通对象 hit 的 shape |
| Theme 等 | slide 基类有 `theme` 取值和重建缓存；母版目录及样式资源另有获取路径 | authored theme token、已解析颜色、画笔缓存是三类数据 |

页地址在代码里由 `sid,cid,slideType` 组合（是否包含显式类型受应用设置控制；不能把 `cid` 一律当 UUID）。`sid`、`slideIndex`、可视序号（也受首编号/过滤影响）、文件的 `p:sldId`、关系 ID 不能互相替换！不掌握真正线上对应表时，报告用明确区分的本地键。

### 1.2 一份演示文稿的可读例子

```text
Manifest: pageSize= W × H; slideOrder=[S256,S257,S258]; Section K=[S257,S258]
M20 MainMasterNode:     shapes=[logo,background-decoration]; theme=T0
L80 ContentMasterNode:  mainMasterId=20; shape slots=[title,subTitle]
L81 ContentMasterNode:  mainMasterId=20; shape slots=[title,bodySlot7,bodySlot8]
S256 SlideNode:         [main=20,layout=80]; shapes=[title#5]
S257 SlideNode:         [main=20,layout=81]; shapes=[title#5,group#17,table#18,chart#19]
S258 SlideNode:         [main=20,layout=81]; shapes=[title#5,picture#17]
S257/group#17:          children=[shape#21,picture#22]
S257/table#18:          rows=[R01,R02]; R01 has C01 controlling C02 ghost
S257/chart#19:          render resource=Q; Q can contain seriesA / seriesA-4
```

`#17` 在两页上不是同一对象；残留一个 `shapeId`，无法可靠地在整个文档中定位。母版非占位 Logo（装饰继承）和版式 Title 占位（与页上对象合成属性）不能都作为页内可拖动对象。Notes 独立；Comment 不是写进文本的数据内容；Animation 可以指向 shape 或 shape 中的文本范围，但不属于对象的静态变换。

## 2. 母版、版式和占位绑定

### 2.1 两级实体和两条索引路径

**R**：`graph-edit.cjs` 用原版主/版式定位方法验证：读 `slide.mainMasterId`，在主要目录找 `Id` 相同的主母版，再从该项的 `ContentMasters` 按 `contentMasterId` 找版式，成功后返回版式 `id/cId` 和主母版的 `mainMasterMoniker`。合成三页分属 M20/L80、M20/L81、M20/L81；故意把 M21 与 L81 拼在一起，返回无结果并记录 `ContentMasterNotFound`。目录中有 Name、SlideLayoutType，不是完整的形状树。另一条原版读取方法在图角色 47 过滤 `layout.mainMasterId==master.sid`，M20 只枚举出 L80、L81。目录已知与实体/图元都已加载也不同，不能把一次 miss 写成文稿永久缺少版式。

**S**：版式菜单有 `MasterId+LayoutId` 成对传入，可能需要等待/分页加载版式目录和资源。背景、static layer、形状背景、文字资源各有查询；已定位的调用链可按 `(mainId,layoutId)` 和相应 shape ID 组装资源依赖。不能假设绘制时必须在本地重算每一条继承样式，或渲染资源请求等于导入图的结构。

### 2.2 三种行为必须分别观察

| 要观察的变化 | 影响对象 | 可区分的输入 |
|---|---|---|
| 共享装饰 | 母版/版式提供 Logo 或水印，本页没有同一 shape | 只改/show-hide 母版普通形状，保留普通页 XML；不能用来推断占位符属性继承 |
| 占位符匹配 | 本页占位对象取某个版式槽位作继承源 | 同 type、不同 idx 的两槽；颠倒布局的 idx 而不动 z-order、shape ID 和 X |
| 局部覆盖 | 页对象带自己的框/属性，缺失则可能继承 | 两页视觉基线相同，一页省略 xfrm，另一页显式写一个相等的 xfrm；只移版式 |

**P**：Microsoft [对 PresentationML 的占位符说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/3ec954b2-37a6-41da-8973-04a592c91fb2) 对 slide→layout 定义同 idx 的继承语义。不要把 layout→master 的匹配、颜色映射、段落级文本样式的全部选择规则简化为「全部按 idx」；不要把 JS 的 `isPlaceholder/placeholderType` 误作 `p:ph@idx`。是否保留用户显式覆盖的几何，需要按属性做文件和运行时双对照。

**P / 已执行**：`fixtures/layout-controls/` 只变更共同的 layout part。两个 `body` 槽，idx 7/8 对应的 X = 914400/5486400 EMU。A 两槽无 local xfrm；B 的 7 有 xfrm 并与基线相同。变体 Move 只移槽 7：python-pptx 读出 A7 1828800、B7 914400。变体 Swap 只交换 idx：读出 A7 5486400、A8 914400，B7 仍保持 914400。该结果是独立 OOXML 读取器，不是 Microsoft Web 或桌面渲染结果。B 在 Swap 后两槽重叠是合格的控制；勿靠截图中的层叠遮挡判断哪一槽匹配。

**下一 agent 的验收**：在同一受控 Web 构建分别采集 3 份新打开的图模型、对象绘制 bounds、导入到模型是否已把继承几何实化。若三份导入时重新写了本地 xfrm 或发生修复，不能从屏幕差异直接推出运行时继承；先比进入渲染器的图。模型版式缓存与本次布局的稿件版本应一并记录。

## 3. 对象、资源与对象内文本

### 3.1 ShapeNode：共同身份和几何

**S/R**：`core3` 36848 注册 `ShapeNode`。图形 allocator 的已复跑原方法把 `sid,cid`、受门控控制的 slideType、shapeId 和 zIndex 写到对象；控制输入 `sid256,cid123,type1,shapeId93,z4` 按这五项发生写入。真实创建时 shape ID 或 creation ID 的分配/回填由相邻路径管理；测试没有拿到服务器分配器。已定位 `shapeCreationId`、比较 shape ID 加 creation ID 的查询，并看见形状从 owner 身份得到 slideId。并列对象按孩子遍历维护 z-index，具体 role1 回调复跑让顺序 `[shape80,shape11]` 成为 z = 1,2，不按 ID 大小排。

**S**：常用框字段固定快照是 `FJ/GJ/nK/BQ`；独立 getter 有持久化的 x/y/w/h，另有旋转、两个翻转、轮廓等。不要仅凭属性名字给内部长度填 EMU：构造器有条件转换，图元、DOM 与 OOXML 均有自己的空间。源中旋转 setter 经舍入并写两项，对外的显示角还可能有 anchor 偏移。记录 raw 字段、API 视图坐标、页面 CSS px 三组值，不在 dump 里偷偷换单位。

| 分支 | 形状所有权和内容 | 到绘制桥 / 未闭合项 |
|---|---|---|
| 普通 shape、文本框、占位符 | 一个 ShapeNode；几何、填充、线和可能的文本 story；`isPlaceholder/placeholderType` | `Box4ShapeModel`；宁可记录实际图元，不把 preset 名误认成完整 outline；占位几何优先级见 §2 |
| 图片 | 页上 shape 外框，资源引用、crop（客户端可见 `pictureCropInfo`），可有裁成形状/效果 | `Box4PictureModel`；资源返回 PNG/JPEG 等不等同于图片节点已被扁平化 |
| 组合 | 组合有自己边界，拥有有序 children；子对象有局部坐标及 ID | `Box4GroupModel` 维护 child ID map 并订阅 anchor 更新；有保留 persisted child frame 的门控分支。不能默认 x/y 相加适用于所有旋转/翻转组合 |
| 连接线 | 也是形状图的一员，可有语义连接与可见路径 | `Box4ConnectorModel`；连接端点、连接点和路由规则需要分开抓证据，不能从线像素倒填 ID |
| 表格 | 外形状 → TableNode → TableRowNode → TableCellNode → 内容；rowId/cellId、行列位置、跨行列与 ghost | 单格文字输入，共同网格。见 §4.3。未验证复杂网格重排、合并撤销的实际全部规则 |
| SmartArt | 外形状，子形状用 modelId；有读取语义节点的分支，关联 ID 决定是否可编辑子文本 | SmartArtPresenter 可为支持的子形状分配文本 presenter；未确认图数据、布局模板与渲染子树完整所有权，也不证明 Wasm 执行图的拓扑布局 |
| Chart | 页上外框与形状身份；固定链接构造分支写 chart 三属性 | `ChartPlayerJson` 或资源 fallback，见 §6 |
| media、OLE、ink、嵌入对象、未知扩展 | 不能因为源里有类型/检测路径，就说所有定义已还原 | 首轮只捕获外框、资源引用、可操作性、fallback 与导出边，不伪造内部结构 |

### 3.2 ParagraphNode、TextBody 和范围

**R**：`ShapeNode.getShapeTextBody` 使用段落和 CP 格式属性投影，原版方法用合成 ParagraphNode getter 回包重放。模型层有 `ParagraphNode`（6505）及 `characterData/characterProperties`，run 是属性跨度；不是每个屏幕 span 一个模型 run。TextBody 是运行时按 shape 展开的文字、字符格式分区、段落格式分区与形状文本框属性。这个形态也有被按需丢弃和重建的路径。不同文本 shape 的 CP 都可以从 0 开始。

```text
源：P1 characterData="office 甲乙"  [0,6) bold Aptos 28；[6,9) 默认
    P2 characterData="第二段"         段落对齐 1
投影：  "office 甲乙\n第二段\n"
shape CP 分段：P1 [0,9)，sep@[9,10)；P2 [10,13)，末分隔 [13,14)
charRunLengths=[6,7,1]  paraRunLengths=[10,4]
替换 CP [1,3) ff→X：
       "oXice 甲乙\n第二段\n"，char=[5,7,1]，para=[9,4]，P2 起点 10→9
```

这两个段落各自仍独立。末尾分隔是此次被观察的投影终结符，不报告成用户额外输入的换行。区间长度按 JS UTF-16；不能拿 Unicode scalar count 或 UTF-8 字节作 CP。同一位置可能因 bidi/段尾 affinity 有不同的光标边；surrogate midpoint、组合字符、ZWJ 和 IME 的合法 cursor stop 由另一层决定，未作全覆盖。

**H：文本索引不变量**：每条 char/para run 长度严格正数且匹配一条属性包，合计覆盖实际内部串长度；logical span 与 paragraph key 放一起；每条 layout range 必须能映射回形状文本快照的同一版本。编写适配器时在分隔符前后、段首、选择反向拖选分别做测试，不能把 `shapeCp===paragraphCp` 当默认。

## 4. 布局：一张页如何生成对象布局和文字行

### 4.1 页和对象的放置

一张幻灯片先有页面尺寸和有限的对象清单。根据当前图和资源，把画布背景、共享母版和版式资源、普通页对象分别映射到坐标空间。anchor/presenter 再按形状类型出局部几何；组合对象需要连接 child-space 到 parent-space 并裁剪/变换绘制。非组形状也要考虑旋转中心、翻转、线宽、阴影和裁剪。写诊断时保留：

```text
OOXML 包的局部尺寸 / 偏移
    → slide model 的单位和 XYWH
    → parent group / page 变换（可能镜像）
    → shape-local bounds 与 text-local bounds（内边距及阅读方向）
    → slide-local 投影
    → viewport CSS / DPR / 像素
```

**P/H**：对标准 Group，子坐标区 `chOff/chExt` 与外部 `off/ext` 是独立的。未旋转、未镜像时 `position = off + (childPos - chOff) * ext/chExt`；不能把这个简化外推为 Microsoft Web 完整 group matrix。本人不需要在 SDK 里做第二套同义页树，但应从源对象的顺序生成带 transform、clip、source key 的可画列表。绘制和命中共享同一版本的变换。

**H：可复原的 placement 记录**：保存 `shapeKey,parentShapeKey, authoredFrame,effectiveFrame, shapeToSlide, ownerLayoutId, paintLayer,zOrder, clip, sourceEpoch`；不要只给用户一个「页布局完成」。诊断时一个图片尺寸变化只应在当前页改变该对象和依赖者，不应导致 Word 式的后页重排。形状 fit-to-text 可能调整自己的外框，不能泛化为每次都框不动或形状间互相挤开。

### 4.2 PPT 文字入口：对象本地断行与字形，不是页级引擎

**S**：`ext-text` 99634、45239 构造 shape 请求。实际包装字段包括 `webTextBody`、`transform2D`、`renderedSlideWidth` / `renderedSlideHeight`、`shapeNodeType`、`correlationId`；body 处理 `bodyPrField` 与段落项，包含文字框 inset、vert/anchor、overflow、字号/字体、bullet、换行、No/Normal/Shape AutoFit 等。变换输入由调用者确定对象边界和旋转翻转，字号与段落样式先从模型解析。不同分支单位要保留；`core.common` 1899 明确读回 `lpu/hpu` 再组装投影。有单段落优化前置条件（如选定属性和值限制）；不能把该分支套到长文本、多段落、竖排或带 bullet 的对象上。

**S/R**：PPT Wasm 胶水调用 `GetShapeBuilderTextDetailsProxy`，wstring JSON → 数值地址；读 UTF-16 JSON 与字段，再释放 `DeleteCharArray`。其他入口做 linebreak 或字体注册，不能用一个 Wasm 文件名承诺所有逻辑。真实布局回包的 JS 消费方解 `renderDataText.renderDataText` 与 `glyphStore.glyphStore.g`；API 形状不是“每页二进制线性内存树”，而是这个桥送回的一个对象局部结果。为了稳定回放，探针 mock ccall 返回地址 2048，自己构造回包，随后**原版 JS decoder/hit** 执行。原生字形整形、语言断词、默认字体回退的输出仍未实跑。

```text
TextLayout JS view (readable shape)
  textToShape / shapeToSlide
  paragraphs: [ range {cp,len}, origin, ... ]
    lines: [ range, line box, offsets, ascent/descent, ... ]
      character items: [ layout box, direction, glyph instances ... ]
  glyph store: (font key, glyphId) -> outline
  draw instance: glyph key + offset + scale/rotation + applicable style
```

布局框不是墨迹的边界。一个字形轮廓可以实例化多次；一个字符项也不必一一对应成品字形。在 R fixture 里字体键 ProbeFont/glyph 41 实例化三次，x 位置 0、6、15，字符框 `[0,6] [6,15] [15,24]`，不是按字切 PNG。真实 ligature/中英文、emoji、段落双向和不同字体回退应另外用真实引擎验证。

**S**：固定客户端有 Composite、按能力/开关决定 PPT Wasm、CanvasKit、Box4/服务端 fallback；字体资源、缓存与预取影响 ready。异步分支有 `isCurrent` 检查。一次返回不能用上一个对象的 CP 或范围，且不能只比较框大小，例如同宽文本编辑仍必须推进相应版本。不要把缓存策略或门控推广成对当前线上所有租户的结论。

### 4.3 表格如何从模型走到格子和文字

**S/R**：表格模型可定位 `TableNode.firstRow`、`TableRowNode.firstColumn`、`Df(row,col)`、`rowCount/columnCount`，格子有 `rowId/cellId,rowSpan,colSpan,isGhostCell,isControllingCell` 和 padding / shading / 段落。DOM 表格几何路径读取 `tr.TableRow.offsetHeight` 和模型列宽，前缀和得到边界；只为 controlling cell 发布覆盖整个 span 的逻辑位置。以下是**重放原版 HTML 几何读取**，行高和列宽注入测试值，不是在测网格求解器：

- 列宽 40/60，行高 30/70，第一行第一格横跨两列：归一化 `(0,0,1,0.3)`。同行 ghost slot 不再发一个独立矩形。
- 第二行两格 `(0,0.3,0.4,0.7)`、`(0.4,0.3,0.6,0.7)`。RTL 则 X 分别为 0.6、0，逻辑列索引没反转。
- 零行高、行数不等这类不完整 DOM 不给出有效形状内命中几何。不能提前用 0 rect 出现一个幽灵光标。

```text
TableShape local frame
 → gridWidths / measuredRowHeights + controlling spans
 → (rowId,cellId) 与 cellRect
 → margin/insets 后的 cell text frame
 → cell-local TextBody / text layout
 → additive text offset + table/slide transform
```

格子内字高、padding、跨行贡献与实际行高有反馈；固定版有 presenter 计算路径和 fallback。上面的 R 控制只证明如何把可用的度量投成格框，不证明原生或 Web 最小行高、内容撑开、span 分配和对齐算法。在 SDK 建对照时，用两个一边撑高的 cell、一个横跨、一个纵跨、一个空 ghost，分别记录 grid、最终 frame、哪个 cell 接收 caret。SmartArt 同理：只有已被排进图形子树的对象文字可共用此入口，不能把 SmartArt 的整体图形布局与文字线排相等。

## 5. 绘制与命中：完整的从源对象到选区路径

### 5.1 已观察到的真实画面和资料

**W**：编辑区被嵌入 OneDrive 的 `WacFrame_PowerPoint_0`。窗口测得编辑台面 1040×585 CSS px；实测局部坐标标题 (130,95.74,780,203)、副标题 (130,307.26,780,142)、椭圆 (703,333,205,190)、照片 (117.60,395.82,244,163)。主编辑区这个状态没有 Canvas DOM，不排除 CanvasKit 或离屏渲染。

| 对象/层 | 实际画的是什么 | 不可推出 |
|---|---|---|
| 页背景 | SVG 背景图元 | 不是说全部母版/背景都是一个 SVG rect |
| 三行标题（退出文本编辑） | 一张 741×187 PNG，由该对象的 SVG image 定位；图片头已核对 | PNG 不等于整页或单字位图；字节在哪生成未锁定 |
| 标题（编辑态） | shape 同位置的 contenteditable，段落、TextRun / NormalTextRun，三行有独立的 Y | 不等于每一行是一个段落，也不等于永远走同一布局服务 |
| 椭圆 | SVG Bézier 路径带填充 #156082，另有对应 hit path、手柄覆盖层 | 不能用 bounding box 代替所有实际 hit |
| 照片 | SVG 定位的 JPEG，独立于标题位图 | 不是选择的文本框把照片也栅格化 |
| 图表（已知另一分支，S/R） | ChartPlayer 场景几何 + 交互树，或者资源形式 fallback | 不能凭另一种 Office 应用的 PNG 认定 PPT 流程 |

**S**：`Box4SlideModel` 知道背景/静态内容、页上视图对象以及动画；不同形状 adapter 提供 fill/line/geometry、资源或 text。固定版支持静态 SVG/相应 Canvas 路径及资源 fallback，目标包括编辑、缩略图和放映但这些调用条件并不相同。关于 PDF/放映、空白投影片、一页全是位图的特例，本规格不外推。

### 5.2 一次点击与一次反向投影

1. **命中哪个对象**：从 viewport 去掉编辑画布 offset/zoom，查场景剪裁、可见对象、z-order 与选中控制柄。看命中面是几何轮廓、描边、图像区域还是占位提示。W 例：一样在椭圆 AABB 内，空角不选中，中心选中；检测到独立 SVG hit path。命中 shape 之后要用 owner + shapeId（必要时 creationId / SmartArt modelId / cellId）回到源。
2. **文字控制在哪**：编辑 HTML 路径有 DOM selection → 语义映射；场景文本路径用逆变换坐标减段落与行原点，比较字符前后缘并返回 affinity。R 合成字符框 x=[0..6,6..15,15..24]，原版 JS 对 x=1,7,16,23 → shape CP=0,1,2,3，最后是前字符侧。此探针不编造双击实际调用了某个私有 native 函数。
3. **语义编辑位置**：`core3` 49298 按投影把 shape-CP + affinity 还原到 ParagraphNode + 段内 CP；用邻接段尾/段首、空段、组合文字做负例。对格子/SmartArt，先切对应局部 story，再算 CP；不能把图表曲线点也塞进文字 CP。
4. **反向画选区**：逻辑 `anchor/focus` 保留可逆方向；当前 TextLayout 生成每行中的可见区间，按 bidi/多行允许多块矩形，矩形经过当前文字/组/页变换和 clip，再在 overlay 绘。形状控制柄来自对象框/旋转而非文字 PNG；图表 hover 来自图表自己的交互键。以上 overlay 合同部分为 H；真实 bidi 选区、跨 shape 文字选择策略、文本高亮如何拆块还有待浏览器验证。

注意不能仅把所有命中落在「当前 slide 的对象外接矩形」，也不能从位图读像素来回答字符位置。最短复现实验是同页顶层椭圆叠在旋转文本框上，分别点空角、描边、文字、旋转手柄。每个样本保存模型 ID、视觉路径、点从 viewport→页→对象的变换、命中的逻辑位置和逆投影边框。

## 6. Chart 与 SmartArt：非同构内容的证据边界

### 6.1 Chart 有四层，必须四问分开

| 层 | ID 与内容 | 能下的结论 |
|---|---|---|
| PPTX 包 | slide `graphicFrame` 内的 c:chart 关系 → Chart part；可有 chart own rId → embedded XLSX | 保留这些部件不代表浏览器已解析工作簿 |
| PPT Web 模型 | `SlideNode → ShapeNode`，外框、身份；链接构造 trace 写 isChart、chartType、链接 | 已确认链接节点的构造，普通嵌入的数据完整性不可从此推导 |
| 绘制 | wrapper 带图表 target bounds；SceneGraph 有路径、文字、颜色、线/裁剪、层级 | 可以用 SVG/图元画。也存在整体图像 fallback |
| 交互 | 按 scene ID 对上 interaction entry；点 ID = seriesId + '-' + 输入 index | 可读标签与 tooltip；并不等于能直接改 series data 并本地重求布局 |

**R**：`ext-edit` 14503 真实链接构造原函数在替身 allocator 上跑出 `isChart=true,chartType=51,linkedWorkbookUrl=...`；锚 48,60，框 400×230，后者是测试宿主提供的值。原版场景和交互解码器对同一 `seriesA` 解析 beginGeometry→beginPath→beginFigure→addLines→endFigure→endPath→endGeometry，交互点标题 Alpha 7 / Beta 19。新增稀疏逆序回包，输入 index=[4,0,3,1]，输出 ID=`seriesA-4/-0/-3/-1`；不是按列表第几项重新编号。**这个验证的 index 属于合成 ChartPlayer 回包，不证明真实服务在所有轴/类型都用 ChartML 原始 idx。**

**P**：带原生线图的四个输入无嵌入预览图依赖；逻辑点 A–E=[7,19,空,14,0]，缓存有 index 0,1,3,4；0≠缺席。marker idx=3 指 D，即使 C 缺值也不能把 D 重编号成可见第三项。*gap/span/zero* 是缺失值的画法，不应自动物化成 authored 数据。现有 LibreOffice 稀疏夹具的输出作为独立对照保存在 evidence，不等于微软在线分支。根据微软 [Chart ExternalData](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.charts.externaldata?view=openxml-3.0.1) 区分嵌入工作簿与外链数据；该 schema 说明与 Web 的链接 Excel actor 不是同一份证据。

**H / 已提供实际实验工具**：对 `fixtures/chart-roundtrip-input.pptx`，只在一次性测试会话把独立文本框的 EDIT_BEFORE 改成 EDIT_AFTER，等 autosave 真正完成，下载新包后用 `package-audit.py`。它检验先看到修改，再检查 owner-scoped 图表→工作簿关系、缓存/轴/点覆盖和 XLSX 格子/公式。正例是本地模拟 unrelated edit，负例含 untouched、point retag、删包，关系 ID 无语义改名不应判丢失；未执行线上保存。即使真实输出 chart/workbook SHA 完全相同也只是与 pass-through 相符，不能据此定位 server/browser 保留位置或宣称可在 JS 中编辑 ChartML。

### 6.2 SmartArt、占位图和编辑能力

**S**：`SmartArtData` 有关联语义的编辑 eligibility 检查：子形状的 associated IDs 要能在语义节点中匹配；`SmartArtPresenter` 以 modelId 维护文本 presenter，并匹配创建标识和变换才能进入相应文字路径。图数据、图布局模板、可编辑语义和最终 SVG fallback 是分离风险。不要以 PPTX 里的生成图已存在来宣布网页做过图形重算。

下一步测试：修改一个语义节点的字符串、增加一个关联节点、修改另一个装饰形状。看图形子树创建 ID 与语义 modelId 是否稳定，文字框是继承图定义还是来自专门 text transform，哪个动作要求资源重生。另外区分嵌入对象、视频和图元：可以移动外框不等于可以改内部数据。

## 7. 编辑、撤销与图更新

### 7.1 改版式：已跑到事务与模型改动

**R**：调用固定 `SlideLayoutActor` 单页方法（ext-edit 10777）。例子 `S256:(20,80) → (20,81)`：比较当前 pair；不同则进入 action，建立事务（本路径 tag=15），标记被修改的 slide，写两个引用，dispose 提交该层，然后发出 `ChangeSlideLayout` 通知。再执行完全相同的 pair 没有开启新事务。测试有独立的原有 shapes 引用，原方法没有直接重建它；未运行服务端重映射、内容替换或最终持久化，不保证旧占位始终原样保留。

**R**：单独跑 `SlideNodeBehavior` 参与失效的原函数：关联主/版式变更 → 调用 master projection 更新钩子 → anchor 16；theme 变化 → 重建 theme、调用更新 → descendants 4；页尺寸相关属性变更 → anchor 192；页 key 字段变更可清掉缓存。实测分支是设置受控的替身 anchor，不把这些变化标志解释成全局 API。原方法改 pair 与观察器都已跑，不代表完整线上串联可见。

**S**：多页命令也先筛出 pair 不同的页，再建立事务并批量变更引用。版式列表可能尚未加载完整，失败/重试要把「查不到有效版式」「目录加载中」「服务器不接受新 pair」区分开。UI 响应后要确认模型和重绘一致，不能只观察按钮状态。

### 7.2 改文本：编辑覆盖层到模型，哪些段已闭合

```text
pointer/键盘/粘贴/IME
 → 当前 shape/text story 与有效 anchor/focus
 → [fromCp,toCp) + 替换文字或属性变更
 → 本地 TextBody 变动（run 区间拆分、收缩、重定位）
 → 模型段落/字符属性更新或具体动作提交       [编辑路径需按宿主分别截取]
 → 改动传播到 text model / 版本
 → 必要时重新 layout / 重排本对象的行
 → 重建画面 / caret / 选择覆盖层
```

**R**：本包的 `shape-text.cjs` 验证的是原版 projection + TextBody.replaceText，输出两个独立 run 分区变化；它**不是**一个已经将 DOM keydown → ParagraphNode → server → 重开跑通的模拟器。**S**：另有 `ReplaceText` 动作分支传 `presentationId,slideId,shapeId,newText,partialEdit`，以及编辑 DOM manager 和 scene 中的字符命中/action invoker；这些入口不能彼此替换。受控编辑测试应同时订阅真实 source node 与 view revision，不要只验证 contenteditable 输入成功或 call 被触发。

真实 IME 测试：分别记录 composing input、commit、取消、回删超出当前 composition、不同焦点路径。禁止把合成键盘事件当真实输入法 acceptance。段落拆/并后如果文档 range 锚点恢复，要在允许的真实节点上验，不把 checkpoint 临时串当持久状态。Undo/Redo 至少要比较模型范围、run、选择方向和输出字形，不能只查字符数。

### 7.3 对象编辑：几何、层级、组、表格、图表不同

| 操作 | 主作用域 | 验收要看 |
|---|---|---|
| 移动、缩放、旋转、翻转 | ShapeNode 的框/角；手势预览可在 presenter anchor | 手势坐标逆变换，预览与 commit 分离；move 不一定需重断行，resize 改实际文字宽度时要查局部布局 |
| 重排对象 | owner 的孩子顺序；zIndex 是视图/顺序跟踪的数值 | 同 slide ID、同对象 ID，paint/hit 都改顺序；不可按 ID 排序 |
| 组合/取消组合 | 形状树所有权、child coordinates、选择恢复 | 已定位 `GroupUngroupShapesActor` 的边界、新组、成员处理、事务和选区刷新；不同条件分支可重建子节点，不假设解除组合永远保 ID |
| 表格粘贴/合并 | 保留 cellId 与控制格关系，文字 story 在格内 | 源有表格单元粘贴 undo gate；跨格操作、span 和源数据保存需要真正的编辑与持久化对照 |
| 链接图表刷新 | 外部工作簿与 resource refresh，不是普通图形文本编辑 | 外框位置与图表内部 draw/tooltip 更新分别观察；不要把 toggle 当产品承诺 |
| 页复制或重排 | Manifest/order 及引用，可能分配新 slide 身份 | master/layout 是否复用或复制需在跨文档时另测；记录 notes、comments、animation 及资源是否重新绑定 |

**S**：固定版有 transaction factory、undo 服务、replication 和校验/恢复代码，文本也有本地格式编辑路径。仍未知：每类操作的完整改动日志 schema、服务器追认/拒绝如何重绑 provisional ID、两端并发冲突如何合并、保存导致哪些未知扩展被重写、图表不可编辑内容如何往返。没有证据支持命名为「CRDT」「OT」或「只提交整页 JSON」。

## 8. 给逆向 agent 的可执行计划

### 8.1 先固定同一观察窗口

1. 先 `bash run-offline.sh`，输出和附带证据逐项对齐。在另一编译版本上不要混用模块号。
2. 只用一次性测试 PPTX。选定 1 个构建、一个文档 revision、渲染模式（编辑/放映/缩略图/导出）、DPR 和语言字体环境。记录客户端 build、asset hash、会话时动作和完成事件，不收集身份令牌或无关文档。
3. 建立 join 表：`package slide id + graph page key + layout pair + shape ID + creation ID + optional modelId/cellId`。一次将来源包、浏览器图、绘制元素、操作后的图和导出包关联。没有绑定依据则留 null，禁止猜 ID 或字段。
4. 每种证据标记是 live、source、replay、PPTX 或独立读取器。修改 snapshot 后所有结果带 epoch；不要把某次旧标签页的 Chart PNG、另一个 deck 的 Workbook 和当次形状编辑拼成一次验证。

### 8.2 优先验收清单

| 编号 | 最小可复现提交 | 必须满足或明确推翻 |
|---|---|---|
| M01 | 两主母版三版式、两页同版式，注入错配对照 | 同一 layout ref 可被正常共享，错配不能悄悄解析到别的主母版 |
| M02 | 本包 Layout 三件套 | 只换布局几何/idx 时，继承槽与显式覆盖产生不同结果；可区分导入实化和运行时继承 |
| M03 | 页序重排、删页、跨 deck 粘贴 1 页 | 页索引变化与稳定键区分；母版、资源、备注和关系重新关联；不落到旧页 |
| L01 | 相同标题换 3 个框宽，英/中/RTL/Emoji/组合字符 | 段落 ID 和文字范围稳定，行范围、字形簇和 caret 合法；记录真实引擎和单位 |
| L02 | clip、正常 AutoFit、shape AutoFit、竖排 | 分离字号、行高、形状外框与本页其余对象的变化 |
| L03 | 两层组、旋转/翻转图片、连线连接两个 shape | 矩阵正/逆变换相符；框/轮廓/裁剪参与正确命中；端点身份不靠像素猜 |
| L04 | 合并格、Ghost、RTL、长文本撑高 | 只命中控制格；量出列宽/行高/内边距；验证 span 在实际合并编辑中是否保持 |
| D01 | 同一标题选中态、编辑态、退出态，记录图元类型 | 不拿任何一张 PNG 推出整个文档的画法；锁定生成方需要实际调用轨迹 |
| D02 | 重叠椭圆空角、边缘、中心及文字/手柄 | 一次点击可映射有效模型 ID；选区反投影使用同一次 layout/view epoch |
| C01 | 普通内嵌图表新鲜导入，缓存与工作簿故意不同 | 采集来源、ChartPlayer/资源、呈现高度/hover，拒绝用单一颜色或对象存在推断数据源 |
| C02 | 本包 chart round-trip，改别的形状再下载 | 先证实保存生效，再验 cache、workbook 与关系；保真不等于浏览器可编辑 |
| C03 | 稀疏原始点与乱序 interaction + axis/series 顺序交叉 | 分别比较 ChartML idx、回包 index、场景 ID 和渲染槽，解决是否同一身份域 |
| E01 | 改版式、undo、redo、切页、重新打开 | 记录本地事务、服务提交、页面/选择恢复；验证保留/改绑占位和 revision 顺序 |
| E02 | 双端同 shape 文字 vs 不同 shape 编辑、故意延迟渲染 | 用可观测操作和 epoch 定位覆盖/合并；报告不含令牌，仅比较已授权测试文件 |
| E03 | 选区向后拖+删除、真实中文输入候选、文本格式区间修改 | 查精确 CP、affinity、逻辑节点，对应 caret 和落盘文本，不以 DOM 字符替代 |
| E04 | PPTX 放入一个网页不支持的可辨识扩展部件 | 先证明 unrelated edit 落盘，再对比未知数据 per-owner；区别语义损失和 rId/文件名重排 |

建议给出一份 JSONL，字段至少为 `run, build, origin, caseId, step, slideKey, masterPair, shapeKey, modelVersion, layoutEpoch, paintEpoch, operation, layer, coordinateSpace, expected, observed, evidenceFile`。每次一次只改一个变量、有对照、有预期分歧；图像比较要和可解释的对象级数据绑定。不把某源代码里某个 branch 可到达当真人会触发。

### 8.3 当前交付的闭合程度

| 范围 | 已闭合到哪 | 尚未闭合 |
|---|---|---|
| 核心图和两级模板 | 固定类、工厂/角色、查找与共享、原事务部分 | 浏览器启动线上图全部 schema、版式每个属性继承 |
| 文字 | 模型 → TextBody、真实固定 JS 响应解析／字符命中，线上显示形态 | 精确 PPT Wasm 构建与真实原生回包、输入法、全部字符边界/Fonts |
| 图形/表格 | 外框与类型适配、真实 SVG/HTML/PNG、控制 cell 投影 | 复杂组、网格算法、SmartArt 拓扑引擎、媒体、动画时间轴 |
| 图表 | 已知构造路径、Scene/Interactivity、独立 package oracle | 普通嵌入的实时模型和画法选择、图表资源生成位置、实际 Web round-trip |
| 编辑 | 单页版式原事务、view invalidation、TextBody 编辑、命令源定位 | 完整写回、撤销、并发、重开与 serializer 保真 |

## 9. 来源和术语对照

- [Microsoft PowerPoint Web 核心 JS 构建](https://res.public.onecdn.static.microsoft/officeonline/hashed/b533abcccf8273b0/ppteditds.core3.js)；[共用场景与解码](https://res.public.onecdn.static.microsoft/officeonline/hashed/8a72770571e570ed/ppteditds.core.common.js)；[编辑模块](https://res.public.onecdn.static.microsoft/officeonline/hashed/346a90563443f083/ppteditds.ext-edit.js)；[文字请求](https://res.public.onecdn.static.microsoft/officeonline/hashed/fb65e110489493cd/ppteditds.ext-text.js)；[文字 Wasm 胶水](https://res.public.onecdn.static.microsoft/officeonline/hashed/79e868b03071f26a/ppteditds.jswasmtextlayout.js)；[ChartPlayer](https://res.public.onecdn.static.microsoft/officeonline/hashed/f77e077170cea820/ppteditds.gc2chart.js)。原版哈希、资产名和关键源码锚点见索引。
- [PresentationML part graph](https://learn.microsoft.com/en-us/office/open-xml/presentation/structure-of-a-presentationml-document)、[Slide master](https://learn.microsoft.com/en-us/office/open-xml/presentation/working-with-slide-masters)、[Slide layout](https://learn.microsoft.com/en-us/office/open-xml/presentation/working-with-slide-layouts)、[Slide shape tree](https://learn.microsoft.com/en-us/office/open-xml/presentation/how-to-change-the-fill-color-of-a-shape-in-a-presentation)、[备注](https://learn.microsoft.com/en-us/office/open-xml/presentation/working-with-notes-slides)、[批注](https://learn.microsoft.com/en-us/office/open-xml/presentation/how-to-reply-to-a-comment-in-a-presentation)。这些是 OOXML 定义，不是 Web 私有 schema。
- [Microsoft Web 产品功能说明](https://support.microsoft.com/en-us/powerpoint/how-certain-features-behave-in-web-based-powerpoint)。与源码里的分支并列看：固定版代码有 feature-gated 母版视图、链接 Excel 图表路径；不要把租户公开能力说成所有构建路径都不存在，也不要因存在代码宣称人人可用。
