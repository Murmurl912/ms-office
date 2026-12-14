/// 将本地 DOCX/DOC 文档解析并级联决议为 Word Web 排版、断行、增量重排与绘制引擎所需的完整文档模型 JSON。
///
/// 覆盖特性：
/// - 分节页面几何、奇偶页与首页三槽页眉页脚、行号与分栏（等宽/不等宽/连续节平衡输入）
/// - 脚注与分隔符故事（`<w:footnotes>` / `<w:footnoteReference>` / `<w:footnoteRef/>`）
/// - 段落缩进、制表位、行距、自动/上下文段距、孤行/同页/下段同页、段落边框与底纹、多级列表前缀 `Ptl`
/// - 字符中英字体槽切分、上下标、大小写变换、高亮、底纹、单/双/点下划线与删除线、`PAGE`/`NUMPAGES` 动态域
/// - 表格完整二维样式级联、AutoFit 列宽求解、跨行列幽灵网格（`isGhost`）、单元格垂直对齐、底纹与 MS-OI29500 复合边框
/// - 内嵌字体（`fontTable` / `.odttf` 解混淆 SFNT）、行内与浮动图片、DrawingML / VML 矢量形状、形状内嵌文本框故事与图表矢量场景
///
/// 同时支持在同一字体作用域内运行 CSOfficeSDK 原生 `WordLayoutEngine`，输出同口径冷排耗时与页面摘要以便双引擎对照。
library;

import 'dart:convert';
import 'dart:io';
import 'dart:math' as math;
import 'dart:typed_data';

import 'package:drawingml/chart_layout.dart';
import 'package:drawingml/scene.dart';
import 'package:drawingml/text_layout.dart';
import 'package:office_word/office_word.dart';
import 'package:text_layout/text_layout.dart' as tl;

const double _pxPerPt = 96.0 / 72.0;
const double _twipsPerPt = 20.0;
const double _emuPerPt = 12700.0;
const double _lineUnitsPerPt = 294912.0 / 72.0;

Future<void> main(List<String> args) async {
  final options = _CliOptions.parse(args);
  if (options == null) {
    _printUsage();
    exitCode = 64;
    return;
  }

  final fileBytes = await File(options.inputPath).readAsBytes();
  final parseWatch = Stopwatch()..start();
  final packetSource = await WordIo.decode(WordBytesInput(fileBytes));
  final document = WordDocumentCollector.collect(packetSource);
  parseWatch.stop();

  WordResourceStore? resourceStore;
  if (options.embedImages) {
    try {
      resourceStore = WordResourceStore.fromBytes(fileBytes);
    } on FormatException {
      resourceStore = null;
    }
  }

  final store = tl.FontStore.instance;
  final fontScope = (options.embedImages || options.renderCharts || options.runSdk || options.sdkOutPath != null)
      ? store.openScope()
      : null;
  var registeredFaces = 0;

  try {
    if (fontScope != null) {
      if (options.fontsDir != null && Directory(options.fontsDir!).existsSync()) {
        registeredFaces += _registerFontsDirectory(store, fontScope, options.fontsDir!);
      }
      if (options.fallbackFont != null && File(options.fallbackFont!).existsSync()) {
        final fallbackName = _inferFamilyFromPath(options.fallbackFont!);
        store.register(tl.FileFontSource(options.fallbackFont!), family: fallbackName, scope: fontScope).dispose();
        registeredFaces++;
      }
      for (final face in WordEmbeddedFontRegistrar.entriesFor(document.fontTable, document.resources)) {
        face.register(scope: fontScope).dispose();
        registeredFaces++;
      }
    }

    final chartCollection = (fontScope != null && (options.embedImages || options.renderCharts))
        ? tl.FontCollection(scope: fontScope)
        : null;

    final exporter = _WordWebModelExporter(
      document: document,
      resourceStore: resourceStore,
      defaultFontFamily: options.defaultFontFamily,
      exportVectorGraphics: options.embedImages || options.renderCharts,
      chartFontCollection: chartCollection,
      exportEmbeddedFonts: !options.skipEmbeddedFonts,
    );
    final exportWatch = Stopwatch()..start();
    final modelJson = await exporter.exportDocument(sourcePath: options.inputPath);
    exportWatch.stop();
    modelJson['meta'] = {
      ...(modelJson['meta'] as Map<String, Object?>),
      'sdkParseUs': parseWatch.elapsedMicroseconds,
      'modelExportUs': exportWatch.elapsedMicroseconds,
    };

    final outFile = File(options.outputPath);
    await outFile.parent.create(recursive: true);
    await outFile.writeAsString(jsonEncode(modelJson));

    Map<String, Object?>? sdkSummary;
    if ((options.sdkOutPath != null || options.runSdk) && fontScope != null) {
      sdkSummary = _runSdkBenchmarkInScope(
        document: document,
        scope: fontScope,
        registeredFaces: registeredFaces,
        rounds: options.rounds,
      );
      if (options.sdkOutPath != null) {
        final sdkFile = File(options.sdkOutPath!);
        await sdkFile.parent.create(recursive: true);
        await sdkFile.writeAsString(const JsonEncoder.withIndent('  ').convert(sdkSummary));
      }
    }

    stdout.writeln(
      jsonEncode({
        'input': options.inputPath,
        'modelOut': options.outputPath,
        'sdkParseUs': parseWatch.elapsedMicroseconds,
        'modelExportUs': exportWatch.elapsedMicroseconds,
        'sections': (modelJson['sections'] as List<Object?>).length,
        'footnotes': (modelJson['footnotes'] as Map<String, Object?>).length,
        'embeddedFonts': (modelJson['embeddedFonts'] as List<Object?>).length,
        'inlineObjects': (modelJson['inlineObjects'] as Map<String, Object?>).length,
        if (sdkSummary != null) 'sdk': sdkSummary['summary'],
      }),
    );
  } finally {
    if (fontScope != null) {
      store.closeScope(fontScope);
    }
    resourceStore?.close();
  }
}

void _printUsage() {
  stderr.writeln(
    '用法: dart run tool/word_web_engine/export_docx_model.dart '
    '--input <DOCX路径> --out <模型JSON输出路径> '
    '[--fonts-dir <字体目录>] [--fallback-font <TTF路径>] '
    '[--default-font <缺省字体族名>] [--embed-images] [--render-charts] '
    '[--no-embedded-fonts] [--run-sdk] [--sdk-out <SDK结果JSON路径>] [--rounds <轮数>]',
  );
}

final class _CliOptions {
  final String inputPath;
  final String outputPath;
  final String? fontsDir;
  final String? fallbackFont;
  final String defaultFontFamily;
  final bool embedImages;
  final bool renderCharts;
  final bool skipEmbeddedFonts;
  final bool runSdk;
  final String? sdkOutPath;
  final int rounds;

  const _CliOptions({
    required this.inputPath,
    required this.outputPath,
    this.fontsDir,
    this.fallbackFont,
    this.defaultFontFamily = 'Calibri',
    this.embedImages = false,
    this.renderCharts = false,
    this.skipEmbeddedFonts = false,
    this.runSdk = false,
    this.sdkOutPath,
    this.rounds = 1,
  });

  static _CliOptions? parse(List<String> args) {
    String? inputPath;
    String? outputPath;
    String? fontsDir;
    String? fallbackFont;
    var defaultFontFamily = 'Calibri';
    var embedImages = false;
    var renderCharts = false;
    var skipEmbeddedFonts = false;
    var runSdk = false;
    String? sdkOutPath;
    var rounds = 1;

    for (var i = 0; i < args.length; i++) {
      final arg = args[i];
      switch (arg) {
        case '--input' || '--docx':
          if (i + 1 >= args.length) return null;
          inputPath = args[++i];
        case '--out':
          if (i + 1 >= args.length) return null;
          outputPath = args[++i];
        case '--fonts-dir':
          if (i + 1 >= args.length) return null;
          fontsDir = args[++i];
        case '--fallback-font':
          if (i + 1 >= args.length) return null;
          fallbackFont = args[++i];
        case '--default-font':
          if (i + 1 >= args.length) return null;
          defaultFontFamily = args[++i];
        case '--embed-images':
          embedImages = true;
        case '--render-charts':
          renderCharts = true;
        case '--no-embedded-fonts':
          skipEmbeddedFonts = true;
        case '--run-sdk':
          runSdk = true;
        case '--sdk-out':
          if (i + 1 >= args.length) return null;
          sdkOutPath = args[++i];
          runSdk = true;
        case '--rounds':
          if (i + 1 >= args.length) return null;
          rounds = math.max(1, int.tryParse(args[++i]) ?? 1);
        default:
          return null;
      }
    }
    if (inputPath == null || outputPath == null) return null;
    return _CliOptions(
      inputPath: inputPath,
      outputPath: outputPath,
      fontsDir: fontsDir,
      fallbackFont: fallbackFont,
      defaultFontFamily: defaultFontFamily,
      embedImages: embedImages,
      renderCharts: renderCharts,
      skipEmbeddedFonts: skipEmbeddedFonts,
      runSdk: runSdk,
      sdkOutPath: sdkOutPath,
      rounds: rounds,
    );
  }
}

/// 将 `WordDocument` 转换为 Word Web 双分页执行器（WLAD Wasm + JS Page Executor）与行引擎消费的精简模型。
final class _WordWebModelExporter {
  final WordDocument document;
  final WordResourceStore? resourceStore;
  final String defaultFontFamily;
  final bool exportVectorGraphics;
  final tl.FontCollection? chartFontCollection;
  final bool exportEmbeddedFonts;
  late final WordStyleCascade cascade = WordStyleCascade.fromDocument(document);

  int _nextNodeId = 2;
  int _nextImageId = 1;
  final Map<String, int> _styleIntIds = {};
  final Map<String, Map<String, Object?>> _inlineObjects = {};
  final Map<String, Map<String, Object?>> _resources = {};
  final Set<String> _loadedResources = {};
  final Map<StoryId, Map<String, Object?>> _exportedHeaderCache = {};
  final Map<StoryId, Map<String, Object?>> _exportedFooterCache = {};
  final _SimpleListCounter _listCounter = _SimpleListCounter();
  final Set<String> _usedFontFamilies = {};

  _WordWebModelExporter({
    required this.document,
    required this.resourceStore,
    required this.defaultFontFamily,
    required this.exportVectorGraphics,
    required this.chartFontCollection,
    required this.exportEmbeddedFonts,
  });

  int _allocNodeId() => _nextNodeId++;

  int _styleIdFor(String? name) {
    final key = name ?? '__default__';
    return _styleIntIds.putIfAbsent(key, () => _styleIntIds.length + 1);
  }

  Future<Map<String, Object?>> exportDocument({required String sourcePath}) async {
    final defaultTabPt = document.settings.defaultTabStop;
    final defaultTabTwips = math.max(1, ((defaultTabPt > 0 ? defaultTabPt : 36.0) * _twipsPerPt).round());

    final firstSectionWidthPt = document.body.sections.isEmpty
        ? 450.0
        : math.max(
            72.0,
            document.body.sections.first.props.pageSetup.width.toPt() -
                document.body.sections.first.props.pageSetup.margins.left.toPt() -
                document.body.sections.first.props.pageSetup.margins.right.toPt(),
          );

    // 1. 导出脚注、分隔符与尾注附属故事。
    final footnotesOut = <String, Map<String, Object?>>{};
    Map<String, Object?>? footnoteSeparatorJson;
    for (final entry in document.subStories.footnotes.entries) {
      final footnote = entry.value;
      if (footnote.type == FootnoteType.normal) {
        final blocks = await _exportBlockList(
          footnote.children,
          availableWidthPt: firstSectionWidthPt,
          defaultTabTwips: defaultTabTwips,
          listCounter: _SimpleListCounter(),
        );
        footnotesOut['${footnote.id}'] = {
          'id': _allocNodeId(),
          'kind': 13,
          'footnoteId': footnote.id,
          'type': 'normal',
          'children': blocks.isEmpty ? [_buildEmptyParagraph(defaultTabTwips: defaultTabTwips)] : blocks,
        };
      } else if (footnote.type == FootnoteType.separator && footnoteSeparatorJson == null) {
        final sepBlocks = await _exportBlockList(
          footnote.children,
          availableWidthPt: firstSectionWidthPt,
          defaultTabTwips: defaultTabTwips,
          listCounter: _SimpleListCounter(),
          isSeparatorStory: true,
        );
        if (sepBlocks.isNotEmpty) {
          footnoteSeparatorJson = {
            'id': _allocNodeId(),
            'kind': 13,
            'footnoteId': footnote.id,
            'type': 'separator',
            'children': sepBlocks,
          };
        }
      }
    }

    final endnotesOut = <String, Map<String, Object?>>{};
    for (final entry in document.subStories.endnotes.entries) {
      final endnote = entry.value;
      if (endnote.type != FootnoteType.normal) continue;
      final blocks = await _exportBlockList(
        endnote.children,
        availableWidthPt: firstSectionWidthPt,
        defaultTabTwips: defaultTabTwips,
        listCounter: _SimpleListCounter(),
      );
      endnotesOut['${endnote.id}'] = {
        'id': _allocNodeId(),
        'kind': 13,
        'endnoteId': endnote.id,
        'type': 'endnote',
        'children': blocks.isEmpty ? [_buildEmptyParagraph(defaultTabTwips: defaultTabTwips)] : blocks,
      };
    }

    // 2. 导出正文所有分节。
    final sectionsOut = <Map<String, Object?>>[];
    for (final section in document.body.sections) {
      sectionsOut.add(
        await _exportSection(
          section,
          defaultTabTwips: defaultTabTwips,
        ),
      );
    }

    // 3. 提取文档内嵌字体（反混淆后的 SFNT .ttf/.otf 原始字节）。
    final embeddedFontsOut = <Map<String, Object?>>[];
    if (exportEmbeddedFonts) {
      for (final face in WordEmbeddedFontRegistrar.entriesFor(document.fontTable, document.resources)) {
        try {
          final sfntBytes = face.bytes;
          if (sfntBytes.isEmpty) continue;
          _usedFontFamilies.add(face.family);
          embeddedFontsOut.add({
            'family': face.family,
            'weight': face.style.weight,
            'italic': face.style.slant != tl.FontSlant.upright,
            'byteLength': sfntBytes.length,
            'dataBase64': base64Encode(sfntBytes),
          });
        } on Object {
          // 单个损坏或受限内嵌字体条目跳过并回退宿主字体目录。
        }
      }
    }

    final fnCfg = document.settings.footnoteConfig;
    final fnPos = fnCfg?.position == NotePlacementPosition.beneathText ? 0 : 1;

    return {
      'schema': 'word-web-layout-model/2',
      'meta': {
        'sourcePath': sourcePath,
        'defaultTabTwips': defaultTabTwips,
        'defaultFontFamily': defaultFontFamily,
        'usedFontFamilies': _usedFontFamilies.toList()..sort(),
        'evenAndOddHeaders': document.settings.evenAndOddHeaders,
        'footnotePosition': fnPos,
        'footnoteNumberFormat': fnCfg?.numberFormat ?? 'decimal',
        'footnoteStartNumber': fnCfg?.startNumber ?? 1,
        'footnoteRestartRule': (fnCfg?.restartRule ?? NoteRestartRule.continuous).name,
      },
      'documentRootId': 1,
      'sections': sectionsOut,
      'footnotes': footnotesOut,
      if (footnoteSeparatorJson != null) 'footnoteSeparator': footnoteSeparatorJson,
      if (endnotesOut.isNotEmpty) 'endnotes': endnotesOut,
      'embeddedFonts': embeddedFontsOut,
      'inlineObjects': _inlineObjects,
      'resources': _resources,
    };
  }

  Future<Map<String, Object?>?> _exportHeaderFooterStory(
    HeaderFooter? story, {
    required bool isHeader,
    required double bodyWidthPt,
    required int defaultTabTwips,
  }) async {
    if (story == null || story.children.isEmpty) return null;
    final cache = isHeader ? _exportedHeaderCache : _exportedFooterCache;
    if (cache[story.id] case final cached?) return cached;

    final blocks = await _exportBlockList(
      story.children,
      availableWidthPt: bodyWidthPt,
      defaultTabTwips: defaultTabTwips,
      builtInHeader: true,
      listCounter: _SimpleListCounter(),
    );
    if (blocks.isEmpty) return null;
    final node = <String, Object?>{
      'id': _allocNodeId(),
      'kind': isHeader ? 8 : 9,
      'sourceId': story.id.toString(),
      'children': blocks,
    };
    cache[story.id] = node;
    return node;
  }

  Future<Map<String, Object?>> _exportSection(
    Section section, {
    required int defaultTabTwips,
  }) async {
    final sectionId = _allocNodeId();
    final props = section.props;
    final setup = props.pageSetup;
    final margins = setup.margins;

    final pageWidthPt = setup.width.toPt();
    final pageHeightPt = setup.height.toPt();
    final leftPt = margins.left.toPt() + margins.gutter.toPt();
    final rightPt = margins.right.toPt();
    final topPt = margins.top.toPt().abs();
    final bottomPt = margins.bottom.toPt().abs();
    final headerPt = margins.header.toPt();
    final footerPt = margins.footer.toPt();

    final bodyWidthPt = math.max(36.0, pageWidthPt - leftPt - rightPt);
    final bodyHeightPt = math.max(36.0, pageHeightPt - topPt - bottomPt);

    final cols = props.columns;
    final colCount = math.max(1, cols.count);
    final colGapPt = cols.space.toPt();
    final singleColumnWidthPt = cols.equalWidth || cols.customColumns.isEmpty
        ? (colCount <= 1 ? bodyWidthPt : math.max(18.0, (bodyWidthPt - colGapPt * (colCount - 1)) / colCount))
        : cols.customColumns.first.width.toPt();

    // Word Web section break 枚举：2 = newPage, 1 = even/odd, 0 = continuous。
    final webBreakCode = switch (props.breakKind) {
      SectionBreakKind.continuous => 0,
      SectionBreakKind.evenPage || SectionBreakKind.oddPage => 1,
      SectionBreakKind.nextPage || SectionBreakKind.nextColumn => 2,
    };

    // 行号重启模式：0 = 关闭, 1 = 每页, 2 = 每节, 3 = 连续。
    final lineNum = props.lineNumbering;
    final lineNumMode = lineNum == null || (lineNum.countBy ?? 0) <= 0
        ? 0
        : switch (lineNum.restart) {
            LineNumberRestartMode.newSection => 2,
            LineNumberRestartMode.continuous => 3,
            LineNumberRestartMode.newPage || null => 1,
          };

    final effHeaders = section.effectiveHeaders;
    final effFooters = section.effectiveFooters;

    final defaultHeaderJson = await _exportHeaderFooterStory(
      effHeaders.defaultSlot,
      isHeader: true,
      bodyWidthPt: bodyWidthPt,
      defaultTabTwips: defaultTabTwips,
    );
    final firstHeaderJson = await _exportHeaderFooterStory(
      effHeaders.firstPageSlot,
      isHeader: true,
      bodyWidthPt: bodyWidthPt,
      defaultTabTwips: defaultTabTwips,
    );
    final evenHeaderJson = await _exportHeaderFooterStory(
      effHeaders.evenPageSlot,
      isHeader: true,
      bodyWidthPt: bodyWidthPt,
      defaultTabTwips: defaultTabTwips,
    );

    final defaultFooterJson = await _exportHeaderFooterStory(
      effFooters.defaultSlot,
      isHeader: false,
      bodyWidthPt: bodyWidthPt,
      defaultTabTwips: defaultTabTwips,
    );
    final firstFooterJson = await _exportHeaderFooterStory(
      effFooters.firstPageSlot,
      isHeader: false,
      bodyWidthPt: bodyWidthPt,
      defaultTabTwips: defaultTabTwips,
    );
    final evenFooterJson = await _exportHeaderFooterStory(
      effFooters.evenPageSlot,
      isHeader: false,
      bodyWidthPt: bodyWidthPt,
      defaultTabTwips: defaultTabTwips,
    );

    var bodyBlocks = await _exportBlockList(
      section.children,
      availableWidthPt: singleColumnWidthPt,
      defaultTabTwips: defaultTabTwips,
      listCounter: _listCounter,
    );
    if (bodyBlocks.isEmpty) {
      bodyBlocks = [_buildEmptyParagraph(defaultTabTwips: defaultTabTwips)];
    }

    final docFn = document.settings.footnoteConfig;
    final secFn = props.footnoteOverrides;
    final effFnPosEnum = secFn?.position.valueOrNull ?? docFn?.position ?? NotePlacementPosition.pageBottom;
    final effFnPos = effFnPosEnum == NotePlacementPosition.beneathText ? 0 : 1;
    final effFnFormat = secFn?.numberFormat.valueOrNull ?? docFn?.numberFormat ?? 'decimal';
    final effFnStart = secFn?.startNumber.valueOrNull ?? docFn?.startNumber ?? 1;
    final effFnRestart = (secFn?.restartRule.valueOrNull ?? docFn?.restartRule ?? NoteRestartRule.continuous).name;

    return {
      'id': sectionId,
      'kind': 1,
      'sourceId': section.id.toString(),
      'breakCode': webBreakCode,
      'pageWidthPx': pageWidthPt * _pxPerPt,
      'pageHeightPx': pageHeightPt * _pxPerPt,
      'bodyOriginXPx': leftPt * _pxPerPt,
      'bodyOriginYPx': topPt * _pxPerPt,
      'bodyWidthPx': bodyWidthPt * _pxPerPt,
      'bodyHeightPx': bodyHeightPt * _pxPerPt,
      'headerDistancePx': headerPt * _pxPerPt,
      'footerDistancePx': footerPt * _pxPerPt,
      'differentFirstPage': props.hasDifferentFirstPage,
      'evenAndOddHeaders': document.settings.evenAndOddHeaders,
      'isRtlColumns': props.isRightToLeftColumns,
      'pageNumberStart': props.pageNumbering?.start,
      'pageNumberFormat': props.pageNumbering?.format ?? 'decimal',
      'columns': {
        'equalWidth': cols.equalWidth || cols.customColumns.length != colCount,
        'count': colCount,
        'gapPx': colGapPt * _pxPerPt,
        'custom': [
          for (final item in cols.customColumns)
            {
              'widthPx': item.width.toPt() * _pxPerPt,
              'spacePx': (item.spaceAfter?.toPt() ?? 0.0) * _pxPerPt,
            },
        ],
      },
      'lineNumbering': {
        'mode': lineNumMode,
        'start': lineNum?.start ?? 1,
        'countBy': lineNum?.countBy ?? 0,
        'distancePx': (lineNum?.distance?.toPt() ?? 0.0) * _pxPerPt,
      },
      'footnoteProps': {
        'position': effFnPos,
        'numberFormat': effFnFormat,
        'startNumber': effFnStart,
        'restartRule': effFnRestart,
        'columns': props.footnoteColumns.valueOrNull ?? 0,
      },
      'header': defaultHeaderJson,
      'footer': defaultFooterJson,
      'headers': {
        if (defaultHeaderJson != null) 'default': defaultHeaderJson,
        if (firstHeaderJson != null) 'first': firstHeaderJson,
        if (evenHeaderJson != null) 'even': evenHeaderJson,
      },
      'footers': {
        if (defaultFooterJson != null) 'default': defaultFooterJson,
        if (firstFooterJson != null) 'first': firstFooterJson,
        if (evenFooterJson != null) 'even': evenFooterJson,
      },
      'children': bodyBlocks,
    };
  }

  Future<List<Map<String, Object?>>> _exportBlockList(
    Iterable<BlockElement> blocks, {
    required double availableWidthPt,
    required int defaultTabTwips,
    required _SimpleListCounter listCounter,
    TableCellParagraphCascadeBase? tableCascade,
    bool builtInHeader = false,
    bool inTable = false,
    bool isSeparatorStory = false,
  }) async {
    final result = <Map<String, Object?>>[];
    for (final block in blocks) {
      switch (block) {
        case Paragraph():
          result.add(
            await _exportParagraph(
              block,
              defaultTabTwips: defaultTabTwips,
              listCounter: listCounter,
              tableCascade: tableCascade,
              builtInHeader: builtInHeader,
              inTable: inTable,
              isSeparatorStory: isSeparatorStory,
            ),
          );
        case Table():
          result.add(
            await _exportTable(
              block,
              availableWidthPt: availableWidthPt,
              defaultTabTwips: defaultTabTwips,
              listCounter: listCounter,
            ),
          );
        case BlockSdt(:final children):
          result.addAll(
            await _exportBlockList(
              children,
              availableWidthPt: availableWidthPt,
              defaultTabTwips: defaultTabTwips,
              listCounter: listCounter,
              tableCascade: tableCascade,
              builtInHeader: builtInHeader,
              inTable: inTable,
              isSeparatorStory: isSeparatorStory,
            ),
          );
        case OpaqueBlock():
          break;
      }
    }
    return result;
  }

  Future<Map<String, Object?>> _exportTable(
    Table table, {
    required double availableWidthPt,
    required int defaultTabTwips,
    required _SimpleListCounter listCounter,
  }) async {
    final tableId = _allocNodeId();
    final snapshot = TableCascadeResolver.resolveTable(
      document.styles,
      table,
      theme: document.theme,
      settings: document.settings,
    );
    final colCount = math.max(1, snapshot.columnCount);
    final columnWidthsPt = _resolveTableColumnWidthsPt(
      table: table,
      snapshot: snapshot,
      colCount: colCount,
      availableWidthPt: availableWidthPt,
    );

    final tableAlignment = switch (table.props.alignment.valueOrNull ??
        switch (snapshot.tableStyle.alignment) {
          TableHorizontalAlignment.center => TableAlignment.center,
          TableHorizontalAlignment.right => TableAlignment.right,
          _ => null,
        }) {
      TableAlignment.center => 1,
      TableAlignment.right || TableAlignment.end => 2,
      _ => 0,
    };
    final cellSpacingPt = snapshot.tableStyle.cellSpacing ?? 0.0;
    final tableIndentPt = snapshot.tableStyle.indent ?? 0.0;
    final tableShadingArgb = _argbOrNull(snapshot.tableStyle.shading?.solidColor);

    final visibleRows = [
      for (final rowSnap in snapshot.rows)
        if (rowSnap.style.hidden != true) rowSnap
    ];
    final visibleRowCount = visibleRows.length;

    final rowsOut = <Map<String, Object?>>[];
    for (var rIdx = 0; rIdx < visibleRowCount; rIdx++) {
      final rowSnap = visibleRows[rIdx];
      final rowId = _allocNodeId();
      final cellMarginsList = rowSnap.resolveCellMargins(snapshot.tableStyle);
      final effTableBorders = rowSnap.borderExceptions?.inheritFrom(snapshot.tableBorders) ?? snapshot.tableBorders;
      final cellsOut = <Map<String, Object?>>[];

      var gridCursor = 0;
      final gridBefore = rowSnap.sourceRow.props.effectiveGridBefore;
      for (var g = 0; g < gridBefore; g++) {
        cellsOut.add(_buildSyntheticPaddingCell(defaultTabTwips: defaultTabTwips));
        gridCursor++;
      }

      for (var cIdx = 0; cIdx < rowSnap.cells.length; cIdx++) {
        final cellSnap = rowSnap.cells[cIdx];
        final sourceCell = cellSnap.sourceCell;
        final colSpan = math.max(1, sourceCell.props.effectiveGridSpan);
        final rowSpan = math.max(1, cellSnap.rowSpan);
        final isContinuation = cellSnap.vMerge == CellMergeState.continuation;
        final margins = cIdx < cellMarginsList.length ? cellMarginsList[cIdx] : const TableCellMargins();

        final padLeftPt = margins.left ?? 5.4;
        final padRightPt = margins.right ?? 5.4;
        final padTopPt = margins.top ?? 0.0;
        final padBottomPt = margins.bottom ?? 0.0;

        if (isContinuation) {
          // WLAD Pak 网格构建器对每个 ghost cell 推进 1 列；多列横并续接格展开为 colSpan 个 ghost 槽。
          for (var s = 0; s < colSpan; s++) {
            cellsOut.add({
              'id': _allocNodeId(),
              'kind': 6,
              'sourceId': '${sourceCell.id}#$s',
              'colSpan': 1,
              'rowSpan': 0,
              'isGhost': true,
              'verticalAlign': 0,
              'paddingPx': {
                'left': padLeftPt * _pxPerPt,
                'right': padRightPt * _pxPerPt,
                'top': padTopPt * _pxPerPt,
                'bottom': padBottomPt * _pxPerPt,
              },
              'children': const <Map<String, Object?>>[],
            });
          }
          gridCursor += colSpan;
          continue;
        }

        var spannedWidthPt = 0.0;
        for (var k = 0; k < colSpan; k++) {
          final colIdx = gridCursor + k;
          if (colIdx < columnWidthsPt.length) {
            spannedWidthPt += columnWidthsPt[colIdx];
          }
        }
        final cellContentWidthPt = math.max(12.0, spannedWidthPt - padLeftPt - padRightPt);
        var cellChildren = await _exportBlockList(
          sourceCell.children,
          availableWidthPt: cellContentWidthPt,
          defaultTabTwips: defaultTabTwips,
          listCounter: listCounter,
          tableCascade: cellSnap.paragraphCascade,
          inTable: true,
        );
        if (cellChildren.isEmpty) {
          cellChildren = [_buildEmptyParagraph(defaultTabTwips: defaultTabTwips)];
        }

        // Word Web tUg 垂直对齐约定：0 = top, 1 = bottom, 2 = center。
        final vertAlign = switch (cellSnap.style.resolvedVerticalAlignment) {
          TableCellVerticalAlignment.top => 0,
          TableCellVerticalAlignment.bottom => 1,
          TableCellVerticalAlignment.center => 2,
        };

        final endRowIdx = math.min(visibleRowCount, rIdx + rowSpan);
        final bottomRowBorders = endRowIdx > 0 && endRowIdx <= visibleRowCount
            ? (visibleRows[endRowIdx - 1].borderExceptions?.inheritFrom(snapshot.tableBorders) ?? snapshot.tableBorders)
            : effTableBorders;

        final cb = cellSnap.borders;
        final topBorder = cb?.top ?? (rIdx == 0 ? effTableBorders?.top : effTableBorders?.insideH);
        final bottomBorder =
            cb?.bottom ?? (endRowIdx >= visibleRowCount ? bottomRowBorders?.bottom : bottomRowBorders?.insideH);
        final leftBorder = cb?.left ?? (gridCursor == 0 ? effTableBorders?.left : effTableBorders?.insideV);
        final rightBorder =
            cb?.right ?? (gridCursor + colSpan >= colCount ? effTableBorders?.right : effTableBorders?.insideV);

        final cellBordersJson = _encodeResolvedCellBorders(
          top: topBorder,
          bottom: bottomBorder,
          left: leftBorder,
          right: rightBorder,
          insideH: effTableBorders?.insideH,
          outerBottom: snapshot.tableBorders?.bottom,
          outerTop: snapshot.tableBorders?.top,
          tl2br: cb?.topLeftToBottomRight,
          tr2bl: cb?.topRightToBottomLeft,
        );

        final cellShadingArgb = _argbOrNull(cellSnap.backgroundColor) ?? tableShadingArgb;

        cellsOut.add({
          'id': _allocNodeId(),
          'kind': 6,
          'sourceId': sourceCell.id.toString(),
          'colSpan': colSpan,
          'rowSpan': rowSpan,
          'isGhost': false,
          'verticalAlign': vertAlign,
          if (cellShadingArgb != null) 'shadingArgb': cellShadingArgb,
          if (cellBordersJson != null) 'borders': cellBordersJson,
          'paddingPx': {
            'left': padLeftPt * _pxPerPt,
            'right': padRightPt * _pxPerPt,
            'top': padTopPt * _pxPerPt,
            'bottom': padBottomPt * _pxPerPt,
          },
          'children': cellChildren,
        });

        // Box4/WLAD 表格每一行均为满列网格：横向合并主格（colSpan > 1）后紧跟 colSpan - 1 个横向 ghost 槽。
        for (var s = 1; s < colSpan; s++) {
          cellsOut.add({
            'id': _allocNodeId(),
            'kind': 6,
            'sourceId': '${sourceCell.id}#hghost$s',
            'colSpan': 1,
            'rowSpan': 0,
            'isGhost': true,
            'verticalAlign': 0,
            'paddingPx': {
              'left': padLeftPt * _pxPerPt,
              'right': padRightPt * _pxPerPt,
              'top': padTopPt * _pxPerPt,
              'bottom': padBottomPt * _pxPerPt,
            },
            'children': const <Map<String, Object?>>[],
          });
        }
        gridCursor += colSpan;
      }

      while (gridCursor < colCount) {
        cellsOut.add(_buildSyntheticPaddingCell(defaultTabTwips: defaultTabTwips));
        gridCursor++;
      }

      final preferredHeightPt = rowSnap.style.height;
      final heightRuleCode = switch (rowSnap.style.resolvedHeightRule) {
        TableRowHeightRule.auto => 0,
        TableRowHeightRule.atLeast => 1,
        TableRowHeightRule.exact => 2,
      };
      rowsOut.add({
        'id': rowId,
        'kind': 5,
        'sourceId': rowSnap.sourceRow.id.toString(),
        'isHeader': rowSnap.style.resolvedRepeatHeader,
        'keepTogether': rowSnap.style.resolvedCantSplit,
        'heightRule': heightRuleCode,
        'preferredHeightPx': preferredHeightPt != null && preferredHeightPt > 0 ? preferredHeightPt * _pxPerPt : null,
        'cells': cellsOut,
      });
    }

    if (rowsOut.isEmpty) {
      return _buildEmptyParagraph(defaultTabTwips: defaultTabTwips);
    }

    return {
      'id': tableId,
      'kind': 4,
      'sourceId': table.id.toString(),
      'alignment': tableAlignment,
      'indentPx': tableIndentPt * _pxPerPt,
      'cellSpacingPx': cellSpacingPt * _pxPerPt,
      if (tableShadingArgb != null) 'shadingArgb': tableShadingArgb,
      'columnWidthsPx': [for (final w in columnWidthsPt) math.max(4.0, w * _pxPerPt)],
      'rows': rowsOut,
    };
  }

  /// 结合 `<w:tblGrid>`、`<w:tblW>`、单元格首选宽与段落内在最小/自然内容宽度求解表格列宽。
  List<double> _resolveTableColumnWidthsPt({
    required Table table,
    required TableCascadeSnapshot snapshot,
    required int colCount,
    required double availableWidthPt,
  }) {
    var hasExplicitTargetWidth = false;
    var targetTableWidthPt = availableWidthPt;
    if (snapshot.tableStyle.preferredWidth case final pw? when pw > 0) {
      targetTableWidthPt = pw;
      hasExplicitTargetWidth = true;
    } else if (snapshot.tableStyle.preferredWidthPercent case final pct? when pct > 0) {
      targetTableWidthPt = availableWidthPt * (pct / 100.0);
      hasExplicitTargetWidth = true;
    }

    final grid = table.gridColumns;
    if (grid != null && grid.isNotEmpty) {
      final out = List<double>.filled(colCount, 0.0);
      var filledCount = 0;
      var sum = 0.0;
      for (var i = 0; i < colCount && i < grid.length; i++) {
        final pt = grid[i]?.toPt() ?? 0.0;
        if (pt > 0) {
          out[i] = pt;
          sum += pt;
          filledCount++;
        }
      }
      if (filledCount == colCount && sum > 0) {
        if (hasExplicitTargetWidth &&
            snapshot.tableStyle.layout != WordTableLayout.fixed &&
            (sum - targetTableWidthPt).abs() > 2.0) {
          final scale = targetTableWidthPt / sum;
          return [for (final w in out) math.max(12.0, w * scale)];
        }
        return out;
      }
      if (filledCount > 0) {
        final fallback = math.max(18.0, (targetTableWidthPt - sum) / math.max(1, colCount - filledCount));
        for (var i = 0; i < colCount; i++) {
          if (out[i] <= 0) out[i] = fallback;
        }
        return out;
      }
    }

    // 无完整 tblGrid 时，按 OOXML AutoFit 规则结合单元格首选宽与文本最小词宽/单行自然宽分配列宽。
    final colMin = List<double>.filled(colCount, 14.0);
    final colMax = List<double>.filled(colCount, 18.0);
    final colPref = List<double>.filled(colCount, 0.0);
    final multiSpanConstraints = <({int start, int span, double minW, double maxW, double prefW})>[];

    for (final rowSnap in snapshot.rows) {
      if (rowSnap.style.hidden == true) continue;
      final marginsList = rowSnap.resolveCellMargins(snapshot.tableStyle);
      var col = rowSnap.sourceRow.props.effectiveGridBefore;
      for (var cIdx = 0; cIdx < rowSnap.cells.length; cIdx++) {
        final cellSnap = rowSnap.cells[cIdx];
        final cell = cellSnap.sourceCell;
        final span = math.max(1, cell.props.effectiveGridSpan);
        if (col >= colCount) break;
        final clampedSpan = math.min(span, colCount - col);
        if (cellSnap.vMerge == CellMergeState.continuation) {
          col += span;
          continue;
        }

        final margins = cIdx < marginsList.length ? marginsList[cIdx] : const TableCellMargins();
        final padH = (margins.left ?? 5.4) + (margins.right ?? 5.4) + 1.5;
        final prefPt = switch (cell.props.width.valueOrNull) {
          DxaTableMeasure(:final width) => width.toPt(),
          PctTableMeasure(:final percent) => targetTableWidthPt * (percent.value / 5000.0),
          _ => 0.0,
        };
        final (intrinsicMin, intrinsicMax) = _estimateCellIntrinsicWidthsPt(
          cell.children,
          tableCascade: cellSnap.paragraphCascade,
          noWrap: cellSnap.style.noWrap == true,
        );
        final minTotal = math.max(padH + 6.0, padH + intrinsicMin);
        final maxTotal = math.max(minTotal, prefPt > 0 ? prefPt : (padH + intrinsicMax));

        if (clampedSpan == 1) {
          if (minTotal > colMin[col]) colMin[col] = minTotal;
          if (maxTotal > colMax[col]) colMax[col] = maxTotal;
          if (prefPt > colPref[col]) colPref[col] = prefPt;
        } else {
          multiSpanConstraints.add((
            start: col,
            span: clampedSpan,
            minW: minTotal,
            maxW: maxTotal,
            prefW: prefPt,
          ));
        }
        col += span;
      }
    }

    for (final mc in multiSpanConstraints) {
      var curMin = 0.0;
      var curMax = 0.0;
      for (var k = 0; k < mc.span; k++) {
        curMin += colMin[mc.start + k];
        curMax += colMax[mc.start + k];
      }
      if (mc.minW > curMin) {
        final add = (mc.minW - curMin) / mc.span;
        for (var k = 0; k < mc.span; k++) {
          colMin[mc.start + k] += add;
          if (colMax[mc.start + k] < colMin[mc.start + k]) {
            colMax[mc.start + k] = colMin[mc.start + k];
          }
        }
      }
      if (mc.maxW > curMax) {
        final add = (mc.maxW - curMax) / mc.span;
        for (var k = 0; k < mc.span; k++) {
          colMax[mc.start + k] += add;
        }
      }
    }

    for (var i = 0; i < colCount; i++) {
      if (colPref[i] > colMin[i]) {
        colMax[i] = colPref[i];
      }
    }

    var sumMin = 0.0;
    var sumMax = 0.0;
    for (var i = 0; i < colCount; i++) {
      sumMin += colMin[i];
      sumMax += colMax[i];
    }

    final effectiveTarget = hasExplicitTargetWidth
        ? targetTableWidthPt
        : (snapshot.tableStyle.autoWidth == true ? math.min(availableWidthPt, sumMax) : availableWidthPt);

    if (sumMax <= 0) {
      return List<double>.filled(colCount, math.max(18.0, effectiveTarget / colCount));
    }
    if (effectiveTarget >= sumMax) {
      if (!hasExplicitTargetWidth && snapshot.tableStyle.autoWidth == true) {
        return colMax;
      }
      final extra = effectiveTarget - sumMax;
      return [for (var i = 0; i < colCount; i++) colMax[i] + extra * (colMax[i] / sumMax)];
    }
    if (effectiveTarget <= sumMin) {
      final scale = sumMin > 0 ? math.min(1.0, availableWidthPt / sumMin) : 1.0;
      return [for (var i = 0; i < colCount; i++) math.max(12.0, colMin[i] * scale)];
    }

    final flex = sumMax - sumMin;
    final ratio = flex > 0 ? (effectiveTarget - sumMin) / flex : 0.0;
    return [for (var i = 0; i < colCount; i++) colMin[i] + (colMax[i] - colMin[i]) * ratio];
  }

  /// 估算单元格内块序列的最小不可断词宽与单行自然展开宽（单位 pt）。
  (double, double) _estimateCellIntrinsicWidthsPt(
    Iterable<BlockElement> blocks, {
    TableCellParagraphCascadeBase? tableCascade,
    bool noWrap = false,
  }) {
    var maxMinPt = 0.0;
    var maxNaturalPt = 0.0;
    for (final block in blocks) {
      switch (block) {
        case Paragraph():
          final (pStyle, runBase) = cascade.resolveParagraphWithRunBase(block.props, tableCascade: tableCascade);
          final baseSize = pStyle.defaultRunStyle?.fontSize ?? 10.5;
          final indentPt = math.max(0.0, pStyle.indentLeft ?? 0.0) +
              math.max(0.0, pStyle.indentRight ?? 0.0) +
              math.max(0.0, pStyle.firstLineIndent ?? 0.0);
          var lineNatural = indentPt;
          var tokenWidth = 0.0;
          var longestToken = 0.0;
          for (final inline in block.children) {
            if (inline.isDeletedRevision) continue;
            switch (inline) {
              case TextRun(:final text):
                final rStyle = cascade.resolveRun(
                  inline.props,
                  pStyle.defaultRunStyle,
                  paragraphRunBase: runBase,
                  scopes: inline.scopes,
                );
                if (rStyle.hidden == true) continue;
                final fs = rStyle.fontSize ?? baseSize;
                for (final rune in text.runes) {
                  if (rune == 0x20 || rune == 0x09 || rune == 0x0A || rune == 0x0D) {
                    if (tokenWidth > longestToken) longestToken = tokenWidth;
                    tokenWidth = 0.0;
                    lineNatural += fs * 0.28;
                  } else if (_isCjkOrBreakableRune(rune)) {
                    if (tokenWidth > longestToken) longestToken = tokenWidth;
                    tokenWidth = 0.0;
                    if (fs > longestToken) longestToken = fs;
                    lineNatural += fs;
                  } else {
                    final cw = fs * 0.56;
                    tokenWidth += cw;
                    lineNatural += cw;
                  }
                }
              case DrawingRun(:final width) ||
                    ChartRun(:final width) ||
                    VmlRun(:final width) ||
                    OleObjectRun(:final width):
                if (tokenWidth > longestToken) longestToken = tokenWidth;
                tokenWidth = 0.0;
                final wPt = width.toPt();
                if (wPt > longestToken) longestToken = wPt;
                lineNatural += wPt;
              default:
                break;
            }
          }
          if (tokenWidth > longestToken) longestToken = tokenWidth;
          final paraMin = noWrap ? lineNatural : (indentPt + longestToken);
          if (paraMin > maxMinPt) maxMinPt = paraMin;
          if (lineNatural > maxNaturalPt) maxNaturalPt = lineNatural;
        case Table():
          final nestedCols = math.max(1, block.columnCount);
          final nestedMin = nestedCols * 24.0;
          if (nestedMin > maxMinPt) maxMinPt = nestedMin;
          if (nestedMin * 2 > maxNaturalPt) maxNaturalPt = nestedMin * 2;
        case BlockSdt(:final children):
          final (subMin, subMax) = _estimateCellIntrinsicWidthsPt(children, tableCascade: tableCascade, noWrap: noWrap);
          if (subMin > maxMinPt) maxMinPt = subMin;
          if (subMax > maxNaturalPt) maxNaturalPt = subMax;
        case OpaqueBlock():
          break;
      }
    }
    return (maxMinPt, math.max(maxMinPt, maxNaturalPt));
  }

  Map<String, Object?> _buildSyntheticPaddingCell({required int defaultTabTwips}) => {
        'id': _allocNodeId(),
        'kind': 6,
        'sourceId': 'gridBefore',
        'colSpan': 1,
        'rowSpan': 1,
        'isGhost': false,
        'verticalAlign': 0,
        'paddingPx': const {'left': 0.0, 'right': 0.0, 'top': 0.0, 'bottom': 0.0},
        'children': [_buildEmptyParagraph(defaultTabTwips: defaultTabTwips)],
      };

  Map<String, Object?> _buildEmptyParagraph({required int defaultTabTwips}) {
    final defaultStyle = _encodeRunStyle(
      cascade.defaults?.run ?? TextRunStyle(fontFamily: defaultFontFamily, fontSize: 11.0),
      overrideFamily: defaultFontFamily,
    );
    return {
      'id': _allocNodeId(),
      'kind': 2,
      'sourceId': 'synthetic-empty',
      'readerProps': {
        'spaceBeforePx': 0.0,
        'spaceAfterPx': 0.0,
        'spaceBeforeAuto': false,
        'spaceAfterAuto': false,
        'contextualSpacing': false,
        'styleId': 0,
        'keepWithNext': false,
        'keepTogether': false,
        'widowControl': true,
        'pageBreakBefore': false,
        'suppressLineNumbers': false,
        'borderTopWidthPx': 0.0,
        'borderBottomWidthPx': 0.0,
        'totalCpCount': 1,
        'fields': const <Map<String, Object?>>[],
        'floatingImages': const <Map<String, Object?>>[],
      },
      'lineProps': {
        'indentLeftTwips': 0,
        'indentRightTwips': 0,
        'specialIndentType': 0,
        'specialIndentTwips': 0,
        'lineSpacingRule': 0,
        'lineSpacingValue': 240,
        'alignment': 0,
        'isListParagraph': false,
        'isRtl': 0,
        'listAlignment': 0,
        'defaultTabTwips': defaultTabTwips,
        'tabs': const <Map<String, Object?>>[],
        'runs': [
          {'kind': 0, 'text': '\r', 'style': defaultStyle},
        ],
        'prefixRuns': const <Map<String, Object?>>[],
      },
    };
  }

  Future<Map<String, Object?>> _exportParagraph(
    Paragraph paragraph, {
    required int defaultTabTwips,
    required _SimpleListCounter listCounter,
    TableCellParagraphCascadeBase? tableCascade,
    bool builtInHeader = false,
    bool inTable = false,
    bool isSeparatorStory = false,
  }) async {
    final paraId = _allocNodeId();
    final (style, runBase) = cascade.resolveParagraphWithRunBase(
      paragraph.props,
      tableCascade: tableCascade,
      builtInHeader: builtInHeader,
    );
    final markStyle = cascade.resolveParagraphMarkRun(
      paragraph.markRunProps,
      paragraphStyle: style,
      paragraphRunBase: runBase,
    );
    final baseFontSizePt = style.defaultRunStyle?.fontSize ?? markStyle.fontSize ?? 10.5;

    // 列表编号标签求值。
    final prefixRuns = <Map<String, Object?>>[];
    var isListParagraph = false;
    var listAlignment = 0;
    final listId = style.numberingRef?.numId;
    if (style.numberingRef case final numRef?) {
      final levelDef = cascade.resolveNumberingLevel(numRef.numId, numRef.level);
      if (levelDef != null) {
        final allLevels = cascade.resolveLayoutNumberingLevels(numRef.numId);
        final labelText = listCounter.advance(numRef.numId, numRef.level, allLevels);
        if (labelText.isNotEmpty) {
          isListParagraph = true;
          listAlignment = switch (levelDef.alignment) {
            TextAlign.center => 1,
            TextAlign.right => 2,
            _ => 0,
          };
          final bulletRunStyle = levelDef.runStyle != null ? levelDef.runStyle! : markStyle;
          final family =
              wordFontFamilyForText(bulletRunStyle, labelText) ?? bulletRunStyle.fontFamily ?? defaultFontFamily;
          prefixRuns.add({
            'kind': 0,
            'text': labelText,
            'style': _encodeRunStyle(bulletRunStyle, overrideFamily: family),
          });
        }
      }
    }

    // 缩进（单位 twips；字符单位按字号换算：100 chars = 1 em）。
    final indentLeftPt = (style.indentLeft ?? 0.0) +
        (style.indentLeftChars != null ? (style.indentLeftChars! / 100.0) * baseFontSizePt : 0.0);
    final indentRightPt = (style.indentRight ?? 0.0) +
        (style.indentRightChars != null ? (style.indentRightChars! / 100.0) * baseFontSizePt : 0.0);
    final firstLinePt = (style.firstLineIndent ?? 0.0) +
        (style.firstLineIndentChars != null ? (style.firstLineIndentChars! / 100.0) * baseFontSizePt : 0.0);

    final indentLeftTwips = (indentLeftPt * _twipsPerPt).round();
    final indentRightTwips = (indentRightPt * _twipsPerPt).round();
    final firstLineTwips = (firstLinePt * _twipsPerPt).round();
    final int specialIndentType;
    final int specialIndentTwips;
    if (firstLineTwips > 0) {
      specialIndentType = 1;
      specialIndentTwips = firstLineTwips;
    } else if (firstLineTwips < 0) {
      specialIndentType = 2;
      specialIndentTwips = -firstLineTwips;
    } else {
      specialIndentType = 0;
      specialIndentTwips = 0;
    }

    // 行距：0 = 倍数(240=单倍), 1 = 最小值(line units), 2 = 固定值(line units)。
    final int lineSpacingRule;
    final int lineSpacingValue;
    switch (style.lineHeightRule) {
      case ParagraphLineHeightRule.exact:
        final hPt = style.lineHeight ?? 12.0;
        lineSpacingRule = 2;
        lineSpacingValue = math.max(1, (hPt * _lineUnitsPerPt).round());
      case ParagraphLineHeightRule.atLeast:
        final hPt = style.lineHeight ?? 0.0;
        if (hPt > 0) {
          lineSpacingRule = 1;
          lineSpacingValue = math.max(1, (hPt * _lineUnitsPerPt).round());
        } else {
          lineSpacingRule = 0;
          lineSpacingValue = 240;
        }
      case ParagraphLineHeightRule.multiple || null:
        final factor = style.lineSpacing ?? 1.0;
        lineSpacingRule = 0;
        lineSpacingValue = math.max(24, (factor * 240.0).round());
    }

    // 对齐：0 = left, 1 = center, 2 = right, 3 = justify, 4 = distribute。
    final int alignment;
    if (style.isDistributed) {
      alignment = 4;
    } else {
      alignment = switch (style.alignment) {
        TextAlign.center => 1,
        TextAlign.right => 2,
        TextAlign.justify => 3,
        _ => 0,
      };
    }

    // 段前段后距（Reader 层单位：CSS px）。
    final beforePt = style.spaceBeforeAutoSpacing == true
        ? (inTable ? 0.0 : 14.0)
        : (style.spaceBefore ?? (style.spaceBeforeLines != null ? (style.spaceBeforeLines! / 100.0) * 12.0 : 0.0));
    final afterPt = style.spaceAfterAutoSpacing == true
        ? (inTable ? 0.0 : 14.0)
        : (style.spaceAfter ?? (style.spaceAfterLines != null ? (style.spaceAfterLines! / 100.0) * 12.0 : 0.0));

    // 段落边框与底纹。
    final paraShadingArgb = _argbOrNull(style.shading?.solidColor);
    final paraBordersJson = _encodeParagraphBorders(style.borders);
    final borderTopWidthPx = _paragraphEdgeOffsetPx(style.borders?.top);
    final borderBottomWidthPx = _paragraphEdgeOffsetPx(style.borders?.bottom);

    // 显式制表位（仅保留有效停靠位，过滤 clear 墓碑）。
    final tabsOut = <Map<String, Object?>>[];
    for (final tab in style.tabStopDetails) {
      if (tab.alignment == ParagraphTabAlignment.clear) continue;
      final tabAlign = switch (tab.alignment) {
        ParagraphTabAlignment.left => 0,
        ParagraphTabAlignment.center => 1,
        ParagraphTabAlignment.right => 2,
        ParagraphTabAlignment.decimal => 3,
        ParagraphTabAlignment.bar => 4,
        ParagraphTabAlignment.clear => 0,
      };
      final tabLeader = switch (tab.leader) {
        TabLeader.none => 0,
        TabLeader.dot || TabLeader.middleDot => 1,
        TabLeader.hyphen => 2,
        TabLeader.underscore || TabLeader.heavy => 3,
      };
      tabsOut.add({
        'positionTwips': (tab.position * _twipsPerPt).round(),
        'alignment': tabAlign,
        'leader': tabLeader,
      });
    }
    tabsOut.sort((a, b) => (a['positionTwips'] as int).compareTo(b['positionTwips'] as int));

    // 编译段落内所有行内元素与浮动锚点。
    final runsOut = <Map<String, Object?>>[];
    final fieldsOut = <Map<String, Object?>>[];
    final floatingOut = <Map<String, Object?>>[];
    var cpCursor = 0;
    var hasSeparatorRule = false;

    for (final inline in paragraph.children) {
      if (inline.isDeletedRevision) continue;

      if (inline case FloatingObjectRun(:final element)) {
        final floatObj = await _exportFloatingElement(element, cp: cpCursor, defaultTabTwips: defaultTabTwips);
        floatingOut.add(floatObj);
        continue;
      }

      if (inline is InlineMark) continue;

      final runStyle = cascade.resolveRun(
        inline.authoredRunProps,
        style.defaultRunStyle,
        paragraphRunBase: runBase,
        scopes: inline.scopes,
      );
      if (runStyle.hidden == true) continue;

      switch (inline) {
        case TextRun(:final text):
          cpCursor += _appendTextRunsByFontSlot(runsOut, text, runStyle);
        case WordRubyRun(:final baseRuns):
          for (final baseRun in baseRuns) {
            final baseStyle = cascade.resolveRun(
              baseRun.props,
              style.defaultRunStyle,
              paragraphRunBase: runBase,
              scopes: baseRun.scopes,
            );
            if (baseStyle.hidden == true) continue;
            cpCursor += _appendTextRunsByFontSlot(runsOut, baseRun.text, baseStyle);
          }
        case SymbolRun(:final font, :final resolvedText):
          final text = resolvedText.isEmpty ? '?' : resolvedText;
          runsOut.add({
            'kind': 0,
            'text': text,
            'style': _encodeRunStyle(runStyle, overrideFamily: font.isNotEmpty ? font : null),
          });
          cpCursor += text.length;
        case NonBreakingHyphenRun():
          cpCursor += _appendTextRunsByFontSlot(runsOut, '-', runStyle);
        case PositionalTabRun():
          cpCursor += _appendTextRunsByFontSlot(runsOut, '\t', runStyle);
        case BreakRun(:final breakType):
          final (ch, isPageBreak) = switch (breakType) {
            BreakType.page => ('\f', true),
            BreakType.column => ('\u000e', false),
            BreakType.textWrapping => ('\v', false),
          };
          runsOut.add({
            'kind': 0,
            'text': ch,
            'style': _encodeRunStyle(runStyle, isPageBreakRun: isPageBreak),
          });
          cpCursor += ch.length;
        case PageFieldRun(:final fieldType, :final cachedText):
          final fieldCode = switch (fieldType) {
            WordFieldType.page => 0,
            WordFieldType.numPages || WordFieldType.sectionPages => 1,
          };
          final display = cachedText.isEmpty ? '1' : cachedText;
          final runIndex = runsOut.length;
          final family = wordFontFamilyForText(runStyle, display) ?? runStyle.fontFamily ?? defaultFontFamily;
          runsOut.add({
            'kind': 0,
            'text': display,
            'style': _encodeRunStyle(runStyle, overrideFamily: family),
          });
          fieldsOut.add({
            'cp': cpCursor,
            'cpLength': display.length,
            'runIndex': runIndex,
            'type': fieldCode,
          });
          cpCursor += display.length;
        case PageReferenceRun(:final cachedText):
          final display = cachedText.isEmpty ? '1' : cachedText;
          cpCursor += _appendTextRunsByFontSlot(runsOut, display, runStyle);
        case EastAsianCompoundAtom(:final text):
          final display = text.isEmpty ? '\u25cb' : text;
          cpCursor += _appendTextRunsByFontSlot(runsOut, display, runStyle);
        case FootnoteReferenceRun(:final footnoteId, :final text, :final customMarkFollows):
          final display = text.isEmpty ? '1' : text;
          final runIndex = runsOut.length;
          final family = wordFontFamilyForText(runStyle, display) ?? runStyle.fontFamily ?? defaultFontFamily;
          runsOut.add({
            'kind': 0,
            'text': display,
            'style': _encodeRunStyle(runStyle, overrideFamily: family),
          });
          fieldsOut.add({
            'cp': cpCursor,
            'cpLength': display.length,
            'runIndex': runIndex,
            'type': 2,
            'footnoteId': footnoteId,
            'customMark': customMarkFollows,
            'displayMark': display,
          });
          cpCursor += display.length;
        case EndnoteReferenceRun(:final endnoteId, :final text):
          final display = text.isEmpty ? 'i' : text;
          fieldsOut.add({
            'cp': cpCursor,
            'cpLength': display.length,
            'runIndex': runsOut.length,
            'type': 4,
            'endnoteId': endnoteId,
            'displayMark': display,
          });
          cpCursor += _appendTextRunsByFontSlot(runsOut, display, runStyle);
        case DynamicMarkerRun(:final kind, :final displayText):
          if (kind == DynamicMarkerKind.separator || kind == DynamicMarkerKind.continuationSeparator) {
            hasSeparatorRule = true;
            final ruleWidthPt = kind == DynamicMarkerKind.continuationSeparator ? 432.0 : 144.0;
            final id = await _registerInlineObject(
              kind: 'separatorRule',
              widthPt: ruleWidthPt,
              heightPt: 2.0,
              label: 'FootnoteSeparator',
            );
            runsOut.add({
              'kind': 1,
              'imageId': id,
              'widthEmu': (ruleWidthPt * _emuPerPt).round(),
              'heightEmu': (2.0 * _emuPerPt).round(),
              'style': _encodeRunStyle(runStyle),
            });
            cpCursor += 1;
          } else if (kind == DynamicMarkerKind.pageNumber) {
            final display = displayText.isEmpty ? '1' : displayText;
            final runIndex = runsOut.length;
            final family = wordFontFamilyForText(runStyle, display) ?? runStyle.fontFamily ?? defaultFontFamily;
            runsOut.add({
              'kind': 0,
              'text': display,
              'style': _encodeRunStyle(runStyle, overrideFamily: family),
            });
            fieldsOut.add({
              'cp': cpCursor,
              'cpLength': display.length,
              'runIndex': runIndex,
              'type': 0,
            });
            cpCursor += display.length;
          } else if (kind == DynamicMarkerKind.footnoteRef) {
            final display = displayText.isEmpty ? '1' : displayText;
            final runIndex = runsOut.length;
            final family = wordFontFamilyForText(runStyle, display) ?? runStyle.fontFamily ?? defaultFontFamily;
            runsOut.add({
              'kind': 0,
              'text': display,
              'style': _encodeRunStyle(runStyle, overrideFamily: family),
            });
            fieldsOut.add({
              'cp': cpCursor,
              'cpLength': display.length,
              'runIndex': runIndex,
              'type': 3,
            });
            cpCursor += display.length;
          } else {
            final display = displayText.isEmpty ? '1' : displayText;
            cpCursor += _appendTextRunsByFontSlot(runsOut, display, runStyle);
          }
        case LegacyFormControlRun(:final displayText):
          final display = displayText.isEmpty ? ' ' : displayText;
          cpCursor += _appendTextRunsByFontSlot(runsOut, display, runStyle);
        case DrawingRun(:final width, :final height, :final imageId, :final drawingElement, :final textBoxes):
          final wPt = width.toPt();
          final hPt = height.toPt();
          Map<String, Object?>? vectorScene;
          if (exportVectorGraphics && (imageId == null || textBoxes.isNotEmpty)) {
            vectorScene = await _compileGraphicNodeScene(
              graphic: drawingElement,
              widthPt: wPt,
              heightPt: hPt,
              textBoxes: textBoxes,
              defaultTabTwips: defaultTabTwips,
            );
          }
          final id = await _registerInlineObject(
            kind: imageId != null && textBoxes.isEmpty ? 'image' : 'drawing',
            widthPt: wPt,
            heightPt: hPt,
            resourceId: imageId,
            label: imageId != null ? null : 'Drawing',
            vectorScene: vectorScene,
          );
          runsOut.add({
            'kind': 1,
            'imageId': id,
            'widthEmu': math.max(1, (wPt * _emuPerPt).round()),
            'heightEmu': math.max(1, (hPt * _emuPerPt).round()),
            'style': _encodeRunStyle(runStyle),
          });
          cpCursor += 1;
        case ChartRun(:final width, :final height, :final chartData):
          // Word Web 图表在排版侧为 kind=1 固定尺寸原子（占 1 CP）；当开启矢量绘制时附带纯 Dart 编译出的图表矢量场景。
          final wPt = width.toPt();
          final hPt = height.toPt();
          Map<String, Object?>? chartVectorScene;
          if (chartFontCollection != null) {
            chartVectorScene = await _compileChartVectorScene(
              chartDocument: chartData.chartDocument,
              widthPt: wPt,
              heightPt: hPt,
            );
          }
          final id = await _registerInlineObject(
            kind: 'chart',
            widthPt: wPt,
            heightPt: hPt,
            label: 'Chart',
            vectorScene: chartVectorScene,
          );
          runsOut.add({
            'kind': 1,
            'imageId': id,
            'widthEmu': math.max(1, (wPt * _emuPerPt).round()),
            'heightEmu': math.max(1, (hPt * _emuPerPt).round()),
            'style': _encodeRunStyle(runStyle),
          });
          cpCursor += 1;
        case VmlRun(:final width, :final height, :final vml):
          final wPt = width.toPt();
          final hPt = height.toPt();
          Map<String, Object?>? vmlScene;
          if (exportVectorGraphics) {
            vmlScene = await _compileVmlScene(
              element: vml,
              widthPt: wPt,
              heightPt: hPt,
              defaultTabTwips: defaultTabTwips,
            );
          }
          final id = await _registerInlineObject(
            kind: 'vml',
            widthPt: wPt,
            heightPt: hPt,
            resourceId: vml.imageId,
            label: 'VML',
            vectorScene: vmlScene,
          );
          runsOut.add({
            'kind': 1,
            'imageId': id,
            'widthEmu': math.max(1, (wPt * _emuPerPt).round()),
            'heightEmu': math.max(1, (hPt * _emuPerPt).round()),
            'style': _encodeRunStyle(runStyle),
          });
          cpCursor += 1;
        case OleObjectRun(:final width, :final height, :final previewImageId, :final vmlPreview):
          final id = await _registerInlineObject(
            kind: 'ole',
            widthPt: width.toPt(),
            heightPt: height.toPt(),
            resourceId: previewImageId ?? vmlPreview?.imageId,
            label: 'OLE',
          );
          runsOut.add({
            'kind': 1,
            'imageId': id,
            'widthEmu': math.max(1, (width.toPt() * _emuPerPt).round()),
            'heightEmu': math.max(1, (height.toPt() * _emuPerPt).round()),
            'style': _encodeRunStyle(runStyle),
          });
          cpCursor += 1;
        case MathRun(:final plainText):
          final display = plainText.trim().isEmpty ? '[Math]' : plainText;
          cpCursor += _appendTextRunsByFontSlot(runsOut, display, runStyle);
        case OpaqueInlineAtom():
          break;
        case FloatingObjectRun() || InlineMark():
          break;
      }
    }

    // 追加段尾 '\r'（EOP）：Word Web 行引擎要求每段以 '\r' 结尾，且 totalCpCount 包含该 '\r'。
    if (runsOut.isNotEmpty && runsOut.last['kind'] == 0) {
      final lastRun = runsOut.last;
      lastRun['text'] = '${lastRun['text'] as String}\r';
      cpCursor += 1;
    } else {
      final eopFamily = markStyle.fontFamily ?? markStyle.eastAsiaFontFamily ?? defaultFontFamily;
      runsOut.add({
        'kind': 0,
        'text': '\r',
        'style': _encodeRunStyle(markStyle, overrideFamily: eopFamily),
      });
      cpCursor += 1;
    }

    return {
      'id': paraId,
      'kind': 2,
      'sourceId': paragraph.id.toString(),
      'readerProps': {
        'spaceBeforePx': math.max(0.0, beforePt * _pxPerPt),
        'spaceAfterPx': math.max(0.0, afterPt * _pxPerPt),
        'spaceBeforeAuto': style.spaceBeforeAutoSpacing == true,
        'spaceAfterAuto': style.spaceAfterAutoSpacing == true,
        'contextualSpacing': style.contextualSpacing == true,
        'styleId': _styleIdFor(style.styleId),
        if (listId != null) 'listId': listId,
        'keepWithNext': style.pagination.keepWithNext == true,
        'keepTogether': style.pagination.keepLinesTogether == true,
        'widowControl': style.pagination.widowControl ?? true,
        'pageBreakBefore': !inTable && style.pagination.pageBreakBefore == true,
        'suppressLineNumbers': isSeparatorStory,
        'isSeparatorLine': isSeparatorStory && hasSeparatorRule,
        if (paraShadingArgb != null) 'shadingArgb': paraShadingArgb,
        if (paraBordersJson != null) 'borders': paraBordersJson,
        'borderTopWidthPx': borderTopWidthPx,
        'borderBottomWidthPx': borderBottomWidthPx,
        'totalCpCount': cpCursor,
        'fields': fieldsOut,
        'floatingImages': floatingOut,
      },
      'lineProps': {
        'indentLeftTwips': indentLeftTwips,
        'indentRightTwips': indentRightTwips,
        'specialIndentType': specialIndentType,
        'specialIndentTwips': specialIndentTwips,
        'lineSpacingRule': lineSpacingRule,
        'lineSpacingValue': lineSpacingValue,
        'alignment': alignment,
        'isListParagraph': isListParagraph,
        'isRtl': style.rightToLeft == true ? 1 : 0,
        'listAlignment': listAlignment,
        'defaultTabTwips': defaultTabTwips,
        'tabs': tabsOut,
        'runs': runsOut,
        'prefixRuns': prefixRuns,
      },
    };
  }

  static const Set<String> _latinOnlyFamiliesLower = <String>{
    'aptos',
    'aptos display',
    'aptos narrow',
    'arial',
    'arial black',
    'arial narrow',
    'book antiqua',
    'caladea',
    'calibri',
    'calibri light',
    'cambria',
    'candara',
    'carlito',
    'century gothic',
    'century schoolbook',
    'comic sans ms',
    'consolas',
    'constantia',
    'corbel',
    'courier',
    'courier new',
    'dejavu sans',
    'franklin gothic medium',
    'garamond',
    'geneva',
    'georgia',
    'gill sans mt',
    'helvetica',
    'helvetica neue',
    'impact',
    'liberation mono',
    'liberation sans',
    'liberation serif',
    'lucida console',
    'lucida sans',
    'monotype corsiva',
    'palatino',
    'palatino linotype',
    'roboto',
    'segoe ui',
    'tahoma',
    'times',
    'times new roman',
    'trebuchet ms',
    'verdana',
  };

  /// 清理损坏字族名（如全问号乱码）并剥离作者误写入 `w:rFonts` 的字重/字形后缀（如 `Songti TC Bold`、`... Regular`）。
  (String, bool, bool) _normalizeAuthoredFontFamily(
    String rawFamily, {
    required bool isBold,
    required bool isItalic,
  }) {
    var cleaned = rawFamily.trim();
    if (cleaned.isEmpty || RegExp(r'^\?+$').hasMatch(cleaned)) {
      return ('', isBold, isItalic);
    }
    var bold = isBold;
    var italic = isItalic;
    final lower = cleaned.toLowerCase();
    if (lower.endsWith(' bold italic') && cleaned.length > 12) {
      cleaned = cleaned.substring(0, cleaned.length - 12).trim();
      bold = true;
      italic = true;
    } else if (lower.endsWith(' bold') && cleaned.length > 5) {
      cleaned = cleaned.substring(0, cleaned.length - 5).trim();
      bold = true;
    } else if (lower.endsWith(' italic') && cleaned.length > 7) {
      cleaned = cleaned.substring(0, cleaned.length - 7).trim();
      italic = true;
    } else if (lower.endsWith(' regular') && cleaned.length > 8) {
      cleaned = cleaned.substring(0, cleaned.length - 8).trim();
    }
    return (cleaned, bold, italic);
  }

  String? _cleanOptionalFamily(String? raw) {
    if (raw == null) return null;
    final (cleaned, _, _) = _normalizeAuthoredFontFamily(raw, isBold: false, isItalic: false);
    return cleaned.isEmpty ? null : cleaned;
  }

  /// 按东亚/西文字体槽切分文本，避免单字体槽 `Ndd` 丢失中英混排字体或将汉字落在纯西文字体上。
  int _appendTextRunsByFontSlot(
    List<Map<String, Object?>> target,
    String rawText,
    TextRunStyle style,
  ) {
    if (rawText.isEmpty) return 0;
    final sanitized =
        rawText.replaceAll('\r\n', '\v').replaceAll('\n', '\v').replaceAll('\r', '\v').replaceAll('\u202f', '\u00a0');

    final defaultEastAsia = _cleanOptionalFamily(cascade.defaults?.run.eastAsiaFontFamily) ?? 'SimSun';
    final rawLatin = _cleanOptionalFamily(style.fontFamily);
    final rawEastAsia = _cleanOptionalFamily(style.eastAsiaFontFamily);
    final hasCjk = sanitized.runes.any(_isCjkOrBreakableRune);
    final latinIsPureWestern = rawLatin == null || _latinOnlyFamiliesLower.contains(rawLatin.toLowerCase());
    final eastAsia = rawEastAsia ?? (hasCjk && latinIsPureWestern ? defaultEastAsia : null);
    final latin = rawLatin;

    if (eastAsia == null || latin == null || eastAsia == latin) {
      final family = (hasCjk && latinIsPureWestern ? eastAsia : null) ?? latin ?? eastAsia ?? defaultFontFamily;
      target.add({
        'kind': 0,
        'text': sanitized,
        'style': _encodeRunStyle(style, overrideFamily: family),
      });
      return sanitized.length;
    }

    String? currentFamily;
    final buffer = StringBuffer();
    var written = 0;
    for (final rune in sanitized.runes) {
      final ch = String.fromCharCode(rune);
      final chosen = style.eastAsiaFontFamily != null
          ? (wordFontFamilyForText(style, ch) ?? latin)
          : (_isCjkOrBreakableRune(rune) ? eastAsia : latin);
      if (currentFamily != null && chosen != currentFamily) {
        final chunk = buffer.toString();
        target.add({
          'kind': 0,
          'text': chunk,
          'style': _encodeRunStyle(style, overrideFamily: currentFamily),
        });
        written += chunk.length;
        buffer.clear();
      }
      currentFamily = chosen;
      buffer.write(ch);
    }
    if (buffer.isNotEmpty) {
      final chunk = buffer.toString();
      target.add({
        'kind': 0,
        'text': chunk,
        'style': _encodeRunStyle(style, overrideFamily: currentFamily ?? latin),
      });
      written += chunk.length;
    }
    return written;
  }

  Map<String, Object?> _encodeRunStyle(
    TextRunStyle style, {
    String? overrideFamily,
    bool isPageBreakRun = false,
  }) {
    final rawCandidate = overrideFamily ??
        _cleanOptionalFamily(style.fontFamily) ??
        _cleanOptionalFamily(style.eastAsiaFontFamily) ??
        defaultFontFamily;
    final (normalizedFamily, normBold, normItalic) = _normalizeAuthoredFontFamily(
      rawCandidate,
      isBold: style.fontWeight == FontWeight.bold,
      isItalic: style.fontStyle == FontStyle.italic,
    );
    final fallbackEastAsia = _cleanOptionalFamily(cascade.defaults?.run.eastAsiaFontFamily);
    final effectiveFamily = normalizedFamily.isNotEmpty ? normalizedFamily : (fallbackEastAsia ?? defaultFontFamily);
    _usedFontFamilies.add(effectiveFamily);

    final sizePt = style.fontSize ?? 10.5;
    final halfPoints = math.max(2, (sizePt * 2.0).round());
    final vertAlign = switch (style.vertAlign) {
      RunVerticalAlign.superscript => 1,
      RunVerticalAlign.subscript => 2,
      RunVerticalAlign.baseline => 0,
    };
    final argb = style.color.value & 0xFFFFFFFF;
    final underlineColorArgb = _argbOrNull(style.underlineColor);
    final highlightArgb = _argbOrNull(style.highlightColor);
    final shadingArgb = _argbOrNull(style.backgroundColor);

    return {
      'fontFamily': effectiveFamily,
      'fontSizeHalfPt': halfPoints,
      'bold': normBold,
      'italic': normItalic,
      'kerning': (style.kerningThresholdHalfPoints ?? 0) > 0,
      'underline': style.underline,
      'underlineStyle': style.underlineStyle.name,
      if (underlineColorArgb != null) 'underlineColorArgb': underlineColorArgb,
      'strikethrough': style.strikethrough,
      'strikethroughStyle': style.strikethroughStyle.name,
      'colorArgb': argb == 0 ? 0xFF000000 : argb,
      if (highlightArgb != null) 'highlightArgb': highlightArgb,
      if (shadingArgb != null) 'shadingArgb': shadingArgb,
      'verticalAlign': vertAlign,
      'isPageBreak': isPageBreakRun,
      'allCaps': style.allCaps == true,
      'smallCaps': style.smallCaps == true,
    };
  }

  Future<int> _registerInlineObject({
    required String kind,
    required double widthPt,
    required double heightPt,
    String? resourceId,
    String? label,
    Map<String, Object?>? vectorScene,
  }) async {
    final id = _nextImageId++;
    final resourceKey = await _ensureResourceEmbedded(resourceId);
    _inlineObjects['$id'] = {
      'imageId': id,
      'kind': kind,
      'widthPx': math.max(1.0, widthPt * _pxPerPt),
      'heightPx': math.max(1.0, heightPt * _pxPerPt),
      if (resourceKey != null) 'resourceKey': resourceKey,
      if (label != null) 'label': label,
      if (vectorScene != null) 'vectorScene': vectorScene,
    };
    return id;
  }

  Future<Map<String, Object?>> _exportFloatingElement(
    FloatingElement element, {
    required int cp,
    required int defaultTabTwips,
  }) async {
    final nodeId = _allocNodeId();
    final resourceKey = await _ensureResourceEmbedded(element.imageId ?? element.vmlElement?.imageId);
    final wrapKind = element.wrapType == FloatingWrapType.none ? 0 : 1;

    Map<String, Object?>? vectorScene;
    if (exportVectorGraphics) {
      if (element.drawingElement case final graphic?) {
        vectorScene = await _compileGraphicNodeScene(
          graphic: graphic,
          widthPt: element.width,
          heightPt: element.height,
          textBoxes: element.textBoxes,
          defaultTabTwips: defaultTabTwips,
        );
      } else if (element.vmlElement case final vml?) {
        vectorScene = await _compileVmlScene(
          element: vml,
          widthPt: element.width,
          heightPt: element.height,
          defaultTabTwips: defaultTabTwips,
          fallbackBlocks: element.hasFrameContent ? element.contentBlocks : null,
        );
      } else if (element.hasFrameContent) {
        final contentWidthPt = math.max(12.0, element.width - 14.4);
        final blocks = await _exportBlockList(
          element.contentBlocks,
          availableWidthPt: contentWidthPt,
          defaultTabTwips: defaultTabTwips,
          listCounter: _SimpleListCounter(),
        );
        final wPx = math.max(1.0, element.width * _pxPerPt);
        final hPx = math.max(1.0, element.height * _pxPerPt);
        final fillArgb = _argbOrNull(element.fillColor);
        final strokeArgb = _argbOrNull(element.strokeColor);
        vectorScene = {
          'widthPx': wPx,
          'heightPx': hPx,
          'items': [
            if (fillArgb != null || strokeArgb != null)
              {
                'kind': 'path',
                'd': 'M0 0 L${_fmtNum(wPx)} 0 L${_fmtNum(wPx)} ${_fmtNum(hPx)} L0 ${_fmtNum(hPx)} Z',
                'fillRule': 'nonzero',
                if (fillArgb != null) 'fill': {'kind': 'solid', 'colorArgb': fillArgb},
                if (strokeArgb != null)
                  'stroke': {
                    'colorArgb': strokeArgb,
                    'widthPx': math.max(1.0, element.blockContentBorderWidth * _pxPerPt),
                  },
              },
            {
              'kind': 'textbox',
              'boundsPx': {
                'x': 7.2 * _pxPerPt,
                'y': 3.6 * _pxPerPt,
                'width': math.max(8.0, wPx - 14.4 * _pxPerPt),
                'height': math.max(8.0, hPx - 7.2 * _pxPerPt),
              },
              'verticalAlign': 0,
              'clip': true,
              'blocks': blocks,
            },
          ],
        };
      }
    }

    return {
      'id': nodeId,
      'kind': 10,
      'cp': cp,
      'widthPx': math.max(1.0, element.width * _pxPerPt),
      'heightPx': math.max(1.0, element.height * _pxPerPt),
      'offsetXPx': element.x * _pxPerPt,
      'offsetYPx': element.y * _pxPerPt,
      'wrapKind': wrapKind,
      'wrapSide': element.wrapSide.name,
      'horizontalRef': element.horizontalReference?.name ?? (element.xPageRelative ? 'page' : 'column'),
      'verticalRef': element.verticalReference?.name ?? (element.yPageRelative ? 'page' : 'paragraph'),
      'behindText': element.behindText,
      if (resourceKey != null) 'resourceKey': resourceKey,
      if (vectorScene != null) 'vectorScene': vectorScene,
      'label': element.imageId != null ? 'FloatingImage' : (element.shapeType ?? 'FloatingShape'),
    };
  }

  /// 将 DrawingML `GraphicNode` 编译为宿主无关矢量场景，并递归导出其中承载的 `WordTextBoxStory`。
  Future<Map<String, Object?>?> _compileGraphicNodeScene({
    required GraphicNode graphic,
    required double widthPt,
    required double heightPt,
    required Map<GraphicNodeId, WordTextBoxStory> textBoxes,
    required int defaultTabTwips,
  }) async {
    if (widthPt <= 0 || heightPt <= 0) return null;
    final scene = const GraphicSceneCompiler().compile(
      graphic,
      size: GraphicSize(widthPt, heightPt),
      hostedContentIds: textBoxes.keys.toSet(),
    );
    final items = <Map<String, Object?>>[];
    await _collectGraphicSceneItems(
      node: scene.root,
      textBoxes: textBoxes,
      defaultTabTwips: defaultTabTwips,
      itemsOut: items,
    );
    if (items.isEmpty) return null;
    return {
      'widthPx': widthPt * _pxPerPt,
      'heightPx': heightPt * _pxPerPt,
      'items': items,
    };
  }

  Future<void> _collectGraphicSceneItems({
    required SceneNode node,
    required Map<GraphicNodeId, WordTextBoxStory> textBoxes,
    required int defaultTabTwips,
    required List<Map<String, Object?>> itemsOut,
  }) async {
    if (node.hidden) return;
    switch (node) {
      case SceneGroupNode(:final children):
        for (final child in children) {
          await _collectGraphicSceneItems(
            node: child,
            textBoxes: textBoxes,
            defaultTabTwips: defaultTabTwips,
            itemsOut: itemsOut,
          );
        }
      case ScenePathNode(:final path, :final transform, :final fill, :final stroke):
        final d = _graphicPathToSvgD(path, transform);
        if (d.isEmpty) return;
        final fillJson = await _encodeGraphicFill(fill, path.fillMode);
        final strokeJson = path.stroke ? _encodeGraphicStroke(stroke) : null;
        if (fillJson == null && strokeJson == null) return;
        itemsOut.add({
          'kind': 'path',
          'd': d,
          'fillRule': path.fillRule == GraphicPathFillRule.evenOdd ? 'evenodd' : 'nonzero',
          if (fillJson != null) 'fill': fillJson,
          if (strokeJson != null) 'stroke': strokeJson,
        });
      case ScenePictureNode(
          :final path,
          :final transform,
          :final bounds,
          :final resourceId,
          :final opacity,
          :final stroke
        ):
        final resKey = await _ensureResourceEmbedded(resourceId.value);
        if (resKey == null) return;
        final clipD = _graphicPathToSvgD(path, transform);
        final strokeJson = _encodeGraphicStroke(stroke);
        itemsOut.add({
          'kind': 'picture',
          if (clipD.isNotEmpty) 'clipD': clipD,
          'boundsPx': _rectToPxJson(bounds),
          'resourceKey': resKey,
          'opacity': opacity,
          if (strokeJson != null) 'stroke': strokeJson,
        });
      case SceneHostedContentNode(
          :final sourceNodeId,
          :final transform,
          :final localContentBounds,
          :final textBoxStyle
        ):
        final story = textBoxes[sourceNodeId];
        if (story == null || story.isEmpty) return;
        final tlPt = transform.transformPoint(localContentBounds.topLeft);
        final brPt = transform.transformPoint(localContentBounds.bottomRight);
        final leftPt = math.min(tlPt.x, brPt.x);
        final topPt = math.min(tlPt.y, brPt.y);
        final boxWPt = math.max(8.0, (brPt.x - tlPt.x).abs());
        final boxHPt = math.max(8.0, (brPt.y - tlPt.y).abs());
        final blocks = await _exportBlockList(
          story,
          availableWidthPt: boxWPt,
          defaultTabTwips: defaultTabTwips,
          listCounter: _SimpleListCounter(),
        );
        if (blocks.isEmpty) return;
        final vAlign = switch (textBoxStyle.verticalAnchor) {
          GraphicTextAnchor.top => 0,
          GraphicTextAnchor.bottom => 1,
          GraphicTextAnchor.middle => 2,
        };
        itemsOut.add({
          'kind': 'textbox',
          'boundsPx': {
            'x': leftPt * _pxPerPt,
            'y': topPt * _pxPerPt,
            'width': boxWPt * _pxPerPt,
            'height': boxHPt * _pxPerPt,
          },
          'verticalAlign': vAlign,
          'clip': textBoxStyle.verticalOverflow == GraphicTextVerticalOverflow.clip,
          'blocks': blocks,
        });
      case SceneTextNode(:final body, :final transform, :final localContentBounds, :final textBoxStyle):
        if (!body.hasRenderableContent) return;
        final tlPt = transform.transformPoint(localContentBounds.topLeft);
        final brPt = transform.transformPoint(localContentBounds.bottomRight);
        final leftPt = math.min(tlPt.x, brPt.x);
        final topPt = math.min(tlPt.y, brPt.y);
        final boxWPt = math.max(8.0, (brPt.x - tlPt.x).abs());
        final boxHPt = math.max(8.0, (brPt.y - tlPt.y).abs());
        final convertedBlocks = _convertGraphicTextBodyToModelBlocks(body, defaultTabTwips: defaultTabTwips);
        if (convertedBlocks.isEmpty) return;
        final vAlign = switch (textBoxStyle.verticalAnchor) {
          GraphicTextAnchor.top => 0,
          GraphicTextAnchor.bottom => 1,
          GraphicTextAnchor.middle => 2,
        };
        itemsOut.add({
          'kind': 'textbox',
          'boundsPx': {
            'x': leftPt * _pxPerPt,
            'y': topPt * _pxPerPt,
            'width': boxWPt * _pxPerPt,
            'height': boxHPt * _pxPerPt,
          },
          'verticalAlign': vAlign,
          'clip': false,
          'blocks': convertedBlocks,
        });
      case SceneChartReferenceNode() || ScenePlaceholderNode():
        break;
    }
  }

  /// 将纯 DrawingML `GraphicTextBody`（如 SmartArt 节点文字）转换为 Word Web 段落节点以便统一用 `line-core.wasm` 排版。
  List<Map<String, Object?>> _convertGraphicTextBodyToModelBlocks(
    GraphicTextBody body, {
    required int defaultTabTwips,
  }) {
    final blocks = <Map<String, Object?>>[];
    for (final para in body.paragraphs) {
      final text = para.plainText.replaceAll('\n', '\v').replaceAll('\r', '');
      final defRun = para.style.defaultRunStyle;
      final family = defRun?.fontFamily ?? defaultFontFamily;
      _usedFontFamilies.add(family);
      final sizePt = defRun?.fontSize ?? 10.5;
      final colorArgb = defRun?.color?.argb ?? 0xFF000000;
      final align = switch (para.style.alignment) {
        GraphicTextAlignment.center => 1,
        GraphicTextAlignment.right => 2,
        GraphicTextAlignment.justify || GraphicTextAlignment.justifyLow => 3,
        GraphicTextAlignment.distributed || GraphicTextAlignment.thaiDistributed => 4,
        GraphicTextAlignment.left || null => 0,
      };
      final runStyleJson = {
        'fontFamily': family,
        'fontSizeHalfPt': math.max(2, (sizePt * 2.0).round()),
        'bold': defRun?.fontWeight == GraphicFontWeight.bold,
        'italic': defRun?.fontStyle == GraphicFontStyle.italic,
        'kerning': false,
        'underline': defRun?.underline == true,
        'underlineStyle': defRun?.underline == true ? 'single' : 'none',
        'strikethrough': defRun?.strikethrough == true,
        'strikethroughStyle': defRun?.strikethrough == true ? 'single' : 'none',
        'colorArgb': colorArgb,
        'verticalAlign': 0,
        'isPageBreak': false,
        'allCaps': false,
        'smallCaps': false,
      };
      blocks.add({
        'id': _allocNodeId(),
        'kind': 2,
        'sourceId': 'graphic-para',
        'readerProps': {
          'spaceBeforePx': 0.0,
          'spaceAfterPx': 0.0,
          'spaceBeforeAuto': false,
          'spaceAfterAuto': false,
          'contextualSpacing': false,
          'styleId': 0,
          'keepWithNext': false,
          'keepTogether': false,
          'widowControl': false,
          'pageBreakBefore': false,
          'suppressLineNumbers': true,
          'borderTopWidthPx': 0.0,
          'borderBottomWidthPx': 0.0,
          'totalCpCount': text.length + 1,
          'fields': const <Map<String, Object?>>[],
          'floatingImages': const <Map<String, Object?>>[],
        },
        'lineProps': {
          'indentLeftTwips': 0,
          'indentRightTwips': 0,
          'specialIndentType': 0,
          'specialIndentTwips': 0,
          'lineSpacingRule': 0,
          'lineSpacingValue': 240,
          'alignment': align,
          'isListParagraph': false,
          'isRtl': 0,
          'listAlignment': 0,
          'defaultTabTwips': defaultTabTwips,
          'tabs': const <Map<String, Object?>>[],
          'runs': [
            {'kind': 0, 'text': '$text\r', 'style': runStyleJson},
          ],
          'prefixRuns': const <Map<String, Object?>>[],
        },
      });
    }
    return blocks;
  }

  /// 将 VML 图形（含 `VmlGroup` 嵌套局部坐标系）及其承载的 `WordTextBoxStory` 递归导出为矢量绘制项。
  Future<Map<String, Object?>?> _compileVmlScene({
    required VmlElement element,
    required double widthPt,
    required double heightPt,
    required int defaultTabTwips,
    Iterable<BlockElement>? fallbackBlocks,
  }) async {
    if (!element.style.visible || widthPt <= 0 || heightPt <= 0) return null;
    final wPx = widthPt * _pxPerPt;
    final hPx = heightPt * _pxPerPt;
    final items = <Map<String, Object?>>[];

    await _collectVmlElementItems(
      element: element,
      boxXPt: 0.0,
      boxYPt: 0.0,
      boxWPt: widthPt,
      boxHPt: heightPt,
      defaultTabTwips: defaultTabTwips,
      itemsOut: items,
    );

    if (items.every((it) => it['kind'] != 'textbox') && fallbackBlocks != null && fallbackBlocks.isNotEmpty) {
      final blocks = await _exportBlockList(
        fallbackBlocks,
        availableWidthPt: math.max(12.0, widthPt - 14.4),
        defaultTabTwips: defaultTabTwips,
        listCounter: _SimpleListCounter(),
      );
      if (blocks.isNotEmpty) {
        items.add({
          'kind': 'textbox',
          'boundsPx': {
            'x': 7.2 * _pxPerPt,
            'y': 3.6 * _pxPerPt,
            'width': math.max(8.0, wPx - 14.4 * _pxPerPt),
            'height': math.max(8.0, hPx - 7.2 * _pxPerPt),
          },
          'verticalAlign': 0,
          'clip': true,
          'blocks': blocks,
        });
      }
    }

    if (items.isEmpty) return null;
    return {
      'widthPx': wPx,
      'heightPx': hPx,
      'items': items,
    };
  }

  Future<void> _collectVmlElementItems({
    required VmlElement element,
    required double boxXPt,
    required double boxYPt,
    required double boxWPt,
    required double boxHPt,
    required int defaultTabTwips,
    required List<Map<String, Object?>> itemsOut,
  }) async {
    if (!element.style.visible) return;

    if (element is VmlGroup) {
      final cs = element.coordSystem;
      final originX = cs?.originX ?? 0.0;
      final originY = cs?.originY ?? 0.0;
      final scaleX = (cs != null && cs.sizeX > 0) ? boxWPt / cs.sizeX : 1.0;
      final scaleY = (cs != null && cs.sizeY > 0) ? boxHPt / cs.sizeY : 1.0;

      for (final child in element.children) {
        if (child is VmlLine) {
          final strokeJson = _encodeVmlStroke(child.stroke);
          if (strokeJson != null) {
            final x1Px = (boxXPt + (child.fromX - originX) * scaleX) * _pxPerPt;
            final y1Px = (boxYPt + (child.fromY - originY) * scaleY) * _pxPerPt;
            final x2Px = (boxXPt + (child.toX - originX) * scaleX) * _pxPerPt;
            final y2Px = (boxYPt + (child.toY - originY) * scaleY) * _pxPerPt;
            itemsOut.add({
              'kind': 'path',
              'd': 'M${_fmtNum(x1Px)} ${_fmtNum(y1Px)} L${_fmtNum(x2Px)} ${_fmtNum(y2Px)}',
              'fillRule': 'nonzero',
              'stroke': strokeJson,
            });
          }
          continue;
        }
        final childXPt = boxXPt + (child.style.left - originX) * scaleX;
        final childYPt = boxYPt + (child.style.top - originY) * scaleY;
        final childWPt = child.style.width * scaleX;
        final childHPt = child.style.height * scaleY;
        await _collectVmlElementItems(
          element: child,
          boxXPt: childXPt,
          boxYPt: childYPt,
          boxWPt: childWPt,
          boxHPt: childHPt,
          defaultTabTwips: defaultTabTwips,
          itemsOut: itemsOut,
        );
      }
      return;
    }

    final xPx = boxXPt * _pxPerPt;
    final yPx = boxYPt * _pxPerPt;
    final wPx = math.max(0.0, boxWPt * _pxPerPt);
    final hPx = math.max(0.0, boxHPt * _pxPerPt);

    final fillJson = _encodeVmlFill(element.fill);
    final strokeJson = _encodeVmlStroke(element.stroke);
    if (element is VmlOval) {
      final rx = wPx / 2.0;
      final ry = hPx / 2.0;
      if ((fillJson != null || strokeJson != null) && rx > 0 && ry > 0) {
        itemsOut.add({
          'kind': 'path',
          'd': 'M${_fmtNum(xPx)} ${_fmtNum(yPx + ry)} '
              'A${_fmtNum(rx)} ${_fmtNum(ry)} 0 1 0 ${_fmtNum(xPx + wPx)} ${_fmtNum(yPx + ry)} '
              'A${_fmtNum(rx)} ${_fmtNum(ry)} 0 1 0 ${_fmtNum(xPx)} ${_fmtNum(yPx + ry)} Z',
          'fillRule': 'nonzero',
          if (fillJson != null) 'fill': fillJson,
          if (strokeJson != null) 'stroke': strokeJson,
        });
      }
    } else if (element is VmlLine) {
      if (strokeJson != null) {
        itemsOut.add({
          'kind': 'path',
          'd': 'M${_fmtNum((boxXPt + element.fromX) * _pxPerPt)} ${_fmtNum((boxYPt + element.fromY) * _pxPerPt)} '
              'L${_fmtNum((boxXPt + element.toX) * _pxPerPt)} ${_fmtNum((boxYPt + element.toY) * _pxPerPt)}',
          'fillRule': 'nonzero',
          'stroke': strokeJson,
        });
      }
    } else if ((fillJson != null || strokeJson != null) && wPx > 0 && hPx > 0) {
      itemsOut.add({
        'kind': 'path',
        'd': 'M${_fmtNum(xPx)} ${_fmtNum(yPx)} L${_fmtNum(xPx + wPx)} ${_fmtNum(yPx)} '
            'L${_fmtNum(xPx + wPx)} ${_fmtNum(yPx + hPx)} L${_fmtNum(xPx)} ${_fmtNum(yPx + hPx)} Z',
        'fillRule': 'nonzero',
        if (fillJson != null) 'fill': fillJson,
        if (strokeJson != null) 'stroke': strokeJson,
      });
    }

    if (element.imageId case final imgId?) {
      final resKey = await _ensureResourceEmbedded(imgId);
      if (resKey != null && wPx > 0 && hPx > 0) {
        itemsOut.add({
          'kind': 'picture',
          'boundsPx': {'x': xPx, 'y': yPx, 'width': wPx, 'height': hPx},
          'resourceKey': resKey,
          'opacity': 1.0,
        });
      }
    }

    final localTextBoxes = switch (element) {
      VmlRect(:final textBoxes) ||
      VmlRoundRect(:final textBoxes) ||
      VmlOval(:final textBoxes) ||
      VmlShape(:final textBoxes) =>
        textBoxes,
      _ => null,
    };
    if (localTextBoxes != null) {
      for (final tb in localTextBoxes) {
        final story = tb.blocks;
        if (story == null || story.isEmpty) continue;
        final insetLPx = tb.insetLeft * _pxPerPt;
        final insetTPx = tb.insetTop * _pxPerPt;
        final insetRPx = tb.insetRight * _pxPerPt;
        final insetBPx = tb.insetBottom * _pxPerPt;
        final tbWPx = math.max(8.0, wPx - insetLPx - insetRPx);
        final tbHPx = math.max(8.0, hPx - insetTPx - insetBPx);
        final blocks = await _exportBlockList(
          story,
          availableWidthPt: tbWPx / _pxPerPt,
          defaultTabTwips: defaultTabTwips,
          listCounter: _SimpleListCounter(),
        );
        if (blocks.isEmpty) continue;
        final vAlign = switch (tb.verticalAnchor) {
          VmlTextAnchor.top => 0,
          VmlTextAnchor.bottom => 1,
          VmlTextAnchor.middle => 2,
        };
        itemsOut.add({
          'kind': 'textbox',
          'boundsPx': {'x': xPx + insetLPx, 'y': yPx + insetTPx, 'width': tbWPx, 'height': tbHPx},
          'verticalAlign': vAlign,
          'clip': true,
          'blocks': blocks,
        });
      }
    }
  }

  /// 调用纯 Dart `ChartLayoutEngine` 将 `ChartDocument` 预编译为矢量图表绘制指令集（模拟 Word Web 服务端图表渲染产物）。
  Future<Map<String, Object?>?> _compileChartVectorScene({
    required ChartDocument chartDocument,
    required double widthPt,
    required double heightPt,
  }) async {
    final fonts = chartFontCollection;
    if (fonts == null || widthPt <= 0 || heightPt <= 0) return null;
    try {
      final drawingScene = ChartLayoutEngine(fonts).layout(
        chartDocument,
        viewport: GraphicSize(widthPt, heightPt),
      );
      final items = <Map<String, Object?>>[];
      await _collectDrawingCommands(drawingScene.commands, items);
      if (items.isEmpty) return null;
      return {
        'widthPx': widthPt * _pxPerPt,
        'heightPx': heightPt * _pxPerPt,
        'items': items,
      };
    } on Object {
      return null;
    }
  }

  Future<void> _collectDrawingCommands(
    Iterable<DrawingCommand> commands,
    List<Map<String, Object?>> itemsOut,
  ) async {
    for (final cmd in commands) {
      if (cmd.hidden) continue;
      final combinedTransform = cmd.paintTransform.multiplied(cmd.transform);
      switch (cmd) {
        case DrawingGroup(:final children):
          await _collectDrawingCommands(children, itemsOut);
        case DrawingPath(:final path, :final fill, :final stroke, :final opacity, :final dashPattern):
          final d = _graphicPathToSvgD(path, combinedTransform);
          if (d.isEmpty) continue;
          final fillJson = await _encodeGraphicFill(fill, path.fillMode);
          var strokeJson = path.stroke ? _encodeGraphicStroke(stroke) : null;
          if (strokeJson != null && dashPattern != null && dashPattern.isNotEmpty) {
            strokeJson = {
              ...strokeJson,
              'dashArrayPx': [for (final v in dashPattern) math.max(0.5, v * _pxPerPt)],
            };
          }
          if (fillJson == null && strokeJson == null) continue;
          itemsOut.add({
            'kind': 'path',
            'd': d,
            'fillRule': path.fillRule == GraphicPathFillRule.evenOdd ? 'evenodd' : 'nonzero',
            if (opacity < 1.0) 'opacity': opacity,
            if (fillJson != null) 'fill': fillJson,
            if (strokeJson != null) 'stroke': strokeJson,
          });
        case DrawingRadialPath(:final path, :final colors, :final stops):
          final d = _graphicPathToSvgD(path, combinedTransform);
          if (d.isEmpty || colors.isEmpty) continue;
          itemsOut.add({
            'kind': 'path',
            'd': d,
            'fillRule': path.fillRule == GraphicPathFillRule.evenOdd ? 'evenodd' : 'nonzero',
            'fill': {
              'kind': 'radial',
              'stops': [
                for (var i = 0; i < colors.length; i++)
                  {
                    'offset': i < stops.length ? stops[i] : (i / math.max(1, colors.length - 1)),
                    'colorArgb': colors[i].argb,
                  },
              ],
            },
          });
        case DrawingPicture(:final path, :final bounds, :final resourceId, :final opacity, :final stroke):
          final resKey = await _ensureResourceEmbedded(resourceId.value);
          if (resKey == null) continue;
          final clipD = _graphicPathToSvgD(path, combinedTransform);
          final strokeJson = _encodeGraphicStroke(stroke);
          itemsOut.add({
            'kind': 'picture',
            if (clipD.isNotEmpty) 'clipD': clipD,
            'boundsPx': _rectToPxJson(bounds),
            'resourceKey': resKey,
            'opacity': opacity,
            if (strokeJson != null) 'stroke': strokeJson,
          });
        case DrawingText(:final layout):
          _collectDrawingTextFrame(layout, cmd.paintTransform, itemsOut);
        case DrawingResourceChoice(:final resourceId, :final available, :final missing):
          final resKey = await _ensureResourceEmbedded(resourceId.value);
          await _collectDrawingCommands(resKey != null ? available : missing, itemsOut);
        case DrawingHostedContent():
          break;
      }
    }
  }

  void _collectDrawingTextFrame(
    DrawingTextFrame textFrame,
    AffineTransform2D paintTransform,
    List<Map<String, Object?>> itemsOut,
  ) {
    final orient = paintTransform.multiplied(textFrame.orientation);
    final rotRad = math.atan2(orient.b, orient.a);
    final rotDeg = rotRad * 180.0 / math.pi;
    final baseX = textFrame.bounds.left + textFrame.offset.x;
    final baseY = textFrame.bounds.top + textFrame.offset.y + textFrame.frame.verticalOffset;

    for (final line in textFrame.frame.lines) {
      final baselineYPt = baseY + line.y + line.baseline;
      for (final frag in line.fragments) {
        if (frag is tl.InlineTextFragment) {
          final slice = frag.displayText.substring(frag.displayStart, frag.displayStart + frag.displayLength);
          if (slice.trim().isNotEmpty) {
            final pt = orient.transformPoint(GraphicPoint(baseX + line.x + frag.x, baselineYPt));
            final fragStyle = frag.style;
            final colorArgb = fragStyle?.foregroundArgb ?? 0xFF333333;
            final fontSizePt = frag.fontSize;
            final family = frag.requestedFamily.isEmpty ? defaultFontFamily : frag.requestedFamily;
            itemsOut.add({
              'kind': 'label',
              'xPx': pt.x * _pxPerPt,
              'yPx': pt.y * _pxPerPt,
              'text': slice,
              'fontFamily': family,
              'fontSizePx': fontSizePt * _pxPerPt,
              'bold': (fragStyle?.weight ?? 400) >= 600,
              'italic': fragStyle?.italic == true,
              'colorArgb': colorArgb,
              if (rotDeg.abs() > 0.1) 'rotationDeg': rotDeg,
            });
          }
        }
      }
    }
  }

  Future<Map<String, Object?>?> _encodeGraphicFill(GraphicFill? fill, GraphicPathFillMode fillMode) async {
    if (fill == null || fillMode == GraphicPathFillMode.none) return null;
    final shadeFactor = switch (fillMode) {
      GraphicPathFillMode.darken => 0.6,
      GraphicPathFillMode.darkenLess => 0.8,
      GraphicPathFillMode.lighten => 1.4,
      GraphicPathFillMode.lightenLess => 1.2,
      GraphicPathFillMode.normal || GraphicPathFillMode.none => 1.0,
    };
    switch (fill) {
      case GraphicSolidFill(:final color):
        if (color.alpha == 0) return null;
        return {
          'kind': 'solid',
          'colorArgb': _adjustGraphicColorBrightness(color, shadeFactor),
        };
      case GraphicPatternFill(:final foregroundColor):
        if (foregroundColor.alpha == 0) return null;
        return {
          'kind': 'solid',
          'colorArgb': _adjustGraphicColorBrightness(foregroundColor, shadeFactor),
        };
      case GraphicGradientFill(:final stops, :final kind, :final angle):
        if (stops.isEmpty) return null;
        return {
          'kind': kind == GraphicGradientKind.radial ? 'radial' : 'linear',
          'angleDeg': angle,
          'stops': [
            for (final stop in stops)
              {
                'offset': stop.position.clamp(0.0, 1.0),
                'colorArgb': _adjustGraphicColorBrightness(stop.color, shadeFactor),
              },
          ],
        };
      case GraphicPictureFill(:final resourceId, :final opacity):
        final resKey = await _ensureResourceEmbedded(resourceId.value);
        if (resKey == null) return null;
        return {
          'kind': 'picture',
          'resourceKey': resKey,
          'opacity': opacity,
        };
    }
  }

  Future<String?> _ensureResourceEmbedded(String? rawId) async {
    if (rawId == null || resourceStore == null) return null;
    if (_resources.containsKey(rawId)) return rawId;
    if (_loadedResources.contains(rawId)) return null;
    _loadedResources.add(rawId);

    final mediaEntry = document.resources.media[ResourceId(rawId)];
    if (mediaEntry == null) return null;
    final mime = switch (mediaEntry.format) {
      OfficeMediaFormat.png => 'image/png',
      OfficeMediaFormat.jpeg => 'image/jpeg',
      OfficeMediaFormat.gif => 'image/gif',
      OfficeMediaFormat.webp => 'image/webp',
      OfficeMediaFormat.bmp => 'image/bmp',
      OfficeMediaFormat.svg => 'image/svg+xml',
      _ => null,
    };
    if (mime == null) return null;
    final Uint8List? bytes = await resourceStore!.load(mediaEntry.source);
    if (bytes == null || bytes.isEmpty) return null;
    _resources[rawId] = {
      'mimeType': mime,
      'byteLength': bytes.length,
      'dataUri': 'data:$mime;base64,${base64Encode(bytes)}',
    };
    return rawId;
  }
}

int? _argbOrNull(Color? color) {
  if (color == null || color.alpha == 0) return null;
  return color.value & 0xFFFFFFFF;
}

int _argbOf(Color color) => color.value & 0xFFFFFFFF;

int _adjustGraphicColorBrightness(GraphicColor color, double factor) {
  if (factor == 1.0) return color.argb & 0xFFFFFFFF;
  final r = (color.red * factor).round().clamp(0, 255);
  final g = (color.green * factor).round().clamp(0, 255);
  final b = (color.blue * factor).round().clamp(0, 255);
  return ((color.alpha & 0xFF) << 24) | (r << 16) | (g << 8) | b;
}

Map<String, Object?> _rectToPxJson(GraphicRect rect) => {
      'x': rect.left * _pxPerPt,
      'y': rect.top * _pxPerPt,
      'width': math.max(0.0, rect.width * _pxPerPt),
      'height': math.max(0.0, rect.height * _pxPerPt),
    };

Map<String, Object?>? _encodeGraphicStroke(GraphicStroke? stroke) {
  if (stroke == null || stroke.width <= 0 || stroke.color.alpha == 0) return null;
  final widthPx = stroke.width * _pxPerPt;
  final dashArrayPx = switch (stroke.dash) {
    'dot' || 'sysDot' => [math.max(1.0, widthPx), math.max(2.0, widthPx * 2.0)],
    'dash' || 'sysDash' => [math.max(3.0, widthPx * 4.0), math.max(2.0, widthPx * 2.5)],
    'lgDash' => [math.max(6.0, widthPx * 7.0), math.max(2.5, widthPx * 3.0)],
    'dashDot' || 'sysDashDot' => [
        math.max(3.0, widthPx * 4.0),
        math.max(2.0, widthPx * 2.0),
        math.max(1.0, widthPx),
        math.max(2.0, widthPx * 2.0),
      ],
    _ => null,
  };
  return {
    'colorArgb': stroke.color.argb & 0xFFFFFFFF,
    'widthPx': widthPx,
    'cap': switch (stroke.cap) {
      GraphicStrokeCap.flat => 'butt',
      GraphicStrokeCap.round => 'round',
      GraphicStrokeCap.square => 'square',
    },
    'join': stroke.join.name,
    if (dashArrayPx != null) 'dashArrayPx': dashArrayPx,
  };
}

Map<String, Object?>? _encodeVmlFill(VmlFill? fill) => switch (fill) {
      null || VmlNoFill() => null,
      VmlSolidFill(:final color, :final opacity) => color.alpha == 0 || opacity <= 0
          ? null
          : {
              'kind': 'solid',
              'colorArgb': (((color.alpha * opacity).round().clamp(0, 255) & 0xFF) << 24) | (color.value & 0x00FFFFFF),
            },
      VmlPatternFill(:final foreground) => foreground.alpha == 0
          ? null
          : {
              'kind': 'solid',
              'colorArgb': foreground.value & 0xFFFFFFFF,
            },
      VmlGradientFill(:final stops, :final type, :final angle) => stops.isEmpty
          ? null
          : {
              'kind': type == VmlGradientType.radial ? 'radial' : 'linear',
              'angleDeg': angle,
              'stops': [
                for (final s in stops) {'offset': s.position.clamp(0.0, 1.0), 'colorArgb': s.color.value & 0xFFFFFFFF},
              ],
            },
    };

Map<String, Object?>? _encodeVmlStroke(VmlStroke? stroke) {
  if (stroke == null || stroke.weight <= 0 || stroke.color.alpha == 0) return null;
  final widthPx = stroke.weight * _pxPerPt;
  final dashArrayPx = switch (stroke.dashStyle) {
    VmlDashStyle.solid => null,
    VmlDashStyle.dot => [math.max(1.0, widthPx), math.max(2.0, widthPx * 2.0)],
    VmlDashStyle.dash || VmlDashStyle.longDash => [math.max(3.0, widthPx * 4.0), math.max(2.0, widthPx * 2.5)],
    VmlDashStyle.dashDot || VmlDashStyle.longDashDot || VmlDashStyle.dashDotDot => [
        math.max(3.0, widthPx * 4.0),
        math.max(2.0, widthPx * 2.0),
        math.max(1.0, widthPx),
        math.max(2.0, widthPx * 2.0),
      ],
  };
  return {
    'colorArgb': stroke.color.value & 0xFFFFFFFF,
    'widthPx': widthPx,
    if (dashArrayPx != null) 'dashArrayPx': dashArrayPx,
  };
}

/// 将归一化或坐标空间 `GraphicPath` 经仿射变换直接离散/转换为 CSS px SVG path `d` 字符串。
String _graphicPathToSvgD(GraphicPath path, AffineTransform2D transform) {
  if (path.commands.isEmpty) return '';
  final sx = path.width > 0 ? 1.0 / path.width : 1.0;
  final sy = path.height > 0 ? 1.0 / path.height : 1.0;
  final buf = StringBuffer();
  var curLocalX = 0.0;
  var curLocalY = 0.0;

  for (final cmd in path.commands) {
    switch (cmd) {
      case GraphicMoveTo(:final x, :final y):
        curLocalX = x * sx;
        curLocalY = y * sy;
        final p = transform.transformPoint(GraphicPoint(curLocalX, curLocalY));
        buf.write('M${_fmtNum(p.x * _pxPerPt)} ${_fmtNum(p.y * _pxPerPt)} ');
      case GraphicLineTo(:final x, :final y):
        curLocalX = x * sx;
        curLocalY = y * sy;
        final p = transform.transformPoint(GraphicPoint(curLocalX, curLocalY));
        buf.write('L${_fmtNum(p.x * _pxPerPt)} ${_fmtNum(p.y * _pxPerPt)} ');
      case GraphicQuadraticTo(:final x1, :final y1, :final x2, :final y2):
        final p1 = transform.transformPoint(GraphicPoint(x1 * sx, y1 * sy));
        curLocalX = x2 * sx;
        curLocalY = y2 * sy;
        final p2 = transform.transformPoint(GraphicPoint(curLocalX, curLocalY));
        buf.write(
          'Q${_fmtNum(p1.x * _pxPerPt)} ${_fmtNum(p1.y * _pxPerPt)} '
          '${_fmtNum(p2.x * _pxPerPt)} ${_fmtNum(p2.y * _pxPerPt)} ',
        );
      case GraphicCubicTo(:final x1, :final y1, :final x2, :final y2, :final x3, :final y3):
        final p1 = transform.transformPoint(GraphicPoint(x1 * sx, y1 * sy));
        final p2 = transform.transformPoint(GraphicPoint(x2 * sx, y2 * sy));
        curLocalX = x3 * sx;
        curLocalY = y3 * sy;
        final p3 = transform.transformPoint(GraphicPoint(curLocalX, curLocalY));
        buf.write(
          'C${_fmtNum(p1.x * _pxPerPt)} ${_fmtNum(p1.y * _pxPerPt)} '
          '${_fmtNum(p2.x * _pxPerPt)} ${_fmtNum(p2.y * _pxPerPt)} '
          '${_fmtNum(p3.x * _pxPerPt)} ${_fmtNum(p3.y * _pxPerPt)} ',
        );
      case GraphicArcTo(:final widthRadius, :final heightRadius, :final startAngle, :final sweepAngle):
        final rx = widthRadius * sx;
        final ry = heightRadius * sy;
        if (rx.abs() < 1e-7 || ry.abs() < 1e-7 || sweepAngle.abs() < 1e-7) continue;
        final startRad = startAngle * math.pi / 180.0;
        final sweepRad = sweepAngle * math.pi / 180.0;
        final cx = curLocalX - rx * math.cos(startRad);
        final cy = curLocalY - ry * math.sin(startRad);
        final segCount = math.max(1, (sweepRad.abs() / (math.pi / 2.0)).ceil());
        final step = sweepRad / segCount;
        for (var s = 0; s < segCount; s++) {
          final a0 = startRad + step * s;
          final a1 = a0 + step;
          final alpha = (4.0 / 3.0) * math.tan((a1 - a0) / 4.0);
          final cos0 = math.cos(a0);
          final sin0 = math.sin(a0);
          final cos1 = math.cos(a1);
          final sin1 = math.sin(a1);
          final x0 = cx + rx * cos0;
          final y0 = cy + ry * sin0;
          final c1x = x0 - alpha * rx * sin0;
          final c1y = y0 + alpha * ry * cos0;
          final x3 = cx + rx * cos1;
          final y3 = cy + ry * sin1;
          final c2x = x3 + alpha * rx * sin1;
          final c2y = y3 - alpha * ry * cos1;
          final p1 = transform.transformPoint(GraphicPoint(c1x, c1y));
          final p2 = transform.transformPoint(GraphicPoint(c2x, c2y));
          final p3 = transform.transformPoint(GraphicPoint(x3, y3));
          buf.write(
            'C${_fmtNum(p1.x * _pxPerPt)} ${_fmtNum(p1.y * _pxPerPt)} '
            '${_fmtNum(p2.x * _pxPerPt)} ${_fmtNum(p2.y * _pxPerPt)} '
            '${_fmtNum(p3.x * _pxPerPt)} ${_fmtNum(p3.y * _pxPerPt)} ',
          );
          curLocalX = x3;
          curLocalY = y3;
        }
      case GraphicClose():
        buf.write('Z ');
    }
  }
  return buf.toString().trimRight();
}

String _fmtNum(double v) => v.toStringAsFixed(2);

double _paragraphEdgeOffsetPx(ParagraphBorderLine? line) {
  if (line == null || !line.paints) return 0.0;
  final mult = line.style == ParagraphBorderStyle.double_ ? 3.0 : 1.0;
  return (line.width * mult + line.space) * _pxPerPt;
}

Map<String, Object?>? _encodeParagraphBorderLine(ParagraphBorderLine? line) {
  if (line == null || !line.paints) return null;
  final color = line.color.resolve(automatic: Color.black);
  final styleName = switch (line.style) {
    ParagraphBorderStyle.double_ || ParagraphBorderStyle.doubleWave => 'double',
    ParagraphBorderStyle.dotted || ParagraphBorderStyle.dotDash || ParagraphBorderStyle.dotDotDash => 'dotted',
    ParagraphBorderStyle.dashed || ParagraphBorderStyle.dashSmallGap || ParagraphBorderStyle.dashDotStroked => 'dashed',
    _ => 'single',
  };
  return {
    'style': styleName,
    'widthPx': line.width * _pxPerPt,
    'spacePx': line.space * _pxPerPt,
    'colorArgb': _argbOf(color),
  };
}

Map<String, Object?>? _encodeParagraphBorders(ParagraphBorderSet? borders) {
  if (borders == null) return null;
  final top = _encodeParagraphBorderLine(borders.top);
  final bottom = _encodeParagraphBorderLine(borders.bottom);
  final left = _encodeParagraphBorderLine(borders.left);
  final right = _encodeParagraphBorderLine(borders.right);
  final between = _encodeParagraphBorderLine(borders.between);
  final bar = _encodeParagraphBorderLine(borders.bar);
  if (top == null && bottom == null && left == null && right == null && between == null && bar == null) {
    return null;
  }
  return {
    if (top != null) 'top': top,
    if (bottom != null) 'bottom': bottom,
    if (left != null) 'left': left,
    if (right != null) 'right': right,
    if (between != null) 'between': between,
    if (bar != null) 'bar': bar,
  };
}

Map<String, Object?>? _encodeTableBorderLine(BorderLine? line) {
  if (line == null || !WordTableBorderCompatibility.hasVisibleStroke(line)) return null;
  final bandsPt = WordTableBorderCompatibility.bands(line);
  final thicknessPt = WordTableBorderCompatibility.thickness(line);
  final styleName = switch (line.style) {
    BorderStyle.none => 'none',
    BorderStyle.single => 'single',
    BorderStyle.double_ => 'double',
    BorderStyle.thinThickSmallGap => 'thinThick',
    BorderStyle.thickThinSmallGap => 'thickThin',
    BorderStyle.dashed => 'dashed',
    BorderStyle.dotted => 'dotted',
  };
  final weight = switch (line.style) {
    BorderStyle.none => 0.0,
    BorderStyle.dotted || BorderStyle.dashed => 1.0,
    _ => thicknessPt * 8.0,
  };
  final precedence = switch (line.style) {
    BorderStyle.none => 0,
    BorderStyle.single => 1,
    BorderStyle.double_ => 3,
    BorderStyle.dotted => 6,
    BorderStyle.dashed => 7,
    BorderStyle.thinThickSmallGap => 11,
    BorderStyle.thickThinSmallGap => 12,
  };
  return {
    'style': styleName,
    'widthPx': math.max(0.5, line.width * _pxPerPt),
    'thicknessPx': math.max(0.5, thicknessPt * _pxPerPt),
    'bandsPx': [for (final b in bandsPt) math.max(0.5, b * _pxPerPt)],
    'colorArgb': _argbOf(line.color),
    'weight': weight,
    'precedence': precedence,
  };
}

Map<String, Object?>? _encodeResolvedCellBorders({
  required BorderLine? top,
  required BorderLine? bottom,
  required BorderLine? left,
  required BorderLine? right,
  required BorderLine? insideH,
  required BorderLine? outerBottom,
  required BorderLine? outerTop,
  required BorderLine? tl2br,
  required BorderLine? tr2bl,
}) {
  final topJson = _encodeTableBorderLine(top);
  final bottomJson = _encodeTableBorderLine(bottom);
  final leftJson = _encodeTableBorderLine(left);
  final rightJson = _encodeTableBorderLine(right);
  final insideHJson = _encodeTableBorderLine(insideH);
  final outerBottomJson = _encodeTableBorderLine(outerBottom);
  final outerTopJson = _encodeTableBorderLine(outerTop);
  final tl2brJson = _encodeTableBorderLine(tl2br);
  final tr2blJson = _encodeTableBorderLine(tr2bl);
  if (topJson == null &&
      bottomJson == null &&
      leftJson == null &&
      rightJson == null &&
      tl2brJson == null &&
      tr2blJson == null) {
    return null;
  }
  return {
    if (topJson != null) 'top': topJson,
    if (bottomJson != null) 'bottom': bottomJson,
    if (leftJson != null) 'left': leftJson,
    if (rightJson != null) 'right': rightJson,
    if (insideHJson != null) 'insideH': insideHJson,
    if (outerBottomJson != null) 'outerBottom': outerBottomJson,
    if (outerTopJson != null) 'outerTop': outerTopJson,
    if (tl2brJson != null) 'tl2br': tl2brJson,
    if (tr2blJson != null) 'tr2bl': tr2blJson,
  };
}

bool _isCjkOrBreakableRune(int rune) =>
    (rune >= 0x2E80 && rune <= 0x9FFF) ||
    (rune >= 0xAC00 && rune <= 0xD7AF) ||
    (rune >= 0xF900 && rune <= 0xFAFF) ||
    (rune >= 0xFF00 && rune <= 0xFFEF) ||
    (rune >= 0x20000 && rune <= 0x2FA1F);

/// 轻量 OOXML 多级列表计数器，将 `%1.%2` 模板格式化为 Word Web `Ptl` 列表前缀标签文本。
final class _SimpleListCounter {
  final Map<int, Map<int, int>> _counters = {};
  final Map<int, int> _lastSeenLevel = {};

  String advance(int numId, int level, Map<int, ResolvedNumberingLevel> levels) {
    final levelDef = levels[level];
    if (levelDef == null || levelDef.format == 'none') return '';

    final perNum = _counters.putIfAbsent(numId, () => {});
    final prevLevel = _lastSeenLevel[numId];
    if (prevLevel != null && level < prevLevel) {
      for (final entry in levels.entries) {
        final k = entry.key;
        if (k > level) {
          final restartAfter = entry.value.restartAfterLevel ?? (k - 1);
          if (restartAfter >= level) {
            perNum.remove(k);
          }
        }
      }
    }
    _lastSeenLevel[numId] = level;

    final current = (perNum[level] ?? (levelDef.startAt - 1)) + 1;
    perNum[level] = current;

    if (levelDef.format == 'bullet') {
      return _normalizeBulletText(levelDef.text);
    }

    var text = levelDef.text;
    for (var lvl = 0; lvl <= 8; lvl++) {
      final token = '%${lvl + 1}';
      if (!text.contains(token)) continue;
      final subDef = levels[lvl];
      final val = perNum[lvl] ?? (subDef?.startAt ?? 1);
      final fmt = levelDef.isLegal ? 'decimal' : (subDef?.format ?? 'decimal');
      text = text.replaceAll(token, _formatNumber(val, fmt));
    }
    return text;
  }

  static String _normalizeBulletText(String raw) {
    if (raw.isEmpty) return '\u2022';
    final code = raw.runes.first;
    // Wingdings / Symbol 私有区常见项目符号映射为标准可见 Unicode 圆点，避免无符号字体时显示方框。
    if (code >= 0xF000 && code <= 0xF0FF) {
      return switch (code) {
        0xF06C || 0xF0B7 => '\u2022',
        0xF06E || 0xF0A7 => '\u25AA',
        0xF076 => '\u2756',
        0xF0D8 => '\u27A2',
        0xF0FC => '\u2713',
        _ => '\u2022',
      };
    }
    return raw;
  }

  static String _formatNumber(int value, String format) {
    if (value <= 0) return '$value';
    return switch (format) {
      'lowerLetter' => _toAlpha(value, upper: false),
      'upperLetter' => _toAlpha(value, upper: true),
      'lowerRoman' => _toRoman(value).toLowerCase(),
      'upperRoman' => _toRoman(value),
      'decimalZero' => value < 10 ? '0$value' : '$value',
      'chineseCounting' || 'chineseCountingThousand' || 'ideographTraditional' => _toChinese(value),
      _ => '$value',
    };
  }

  static String _toAlpha(int n, {required bool upper}) {
    final base = upper ? 65 : 97;
    final idx = (n - 1) % 26;
    final count = ((n - 1) ~/ 26) + 1;
    return String.fromCharCode(base + idx) * count;
  }

  static String _toRoman(int number) {
    const pairs = [
      (1000, 'M'),
      (900, 'CM'),
      (500, 'D'),
      (400, 'CD'),
      (100, 'C'),
      (90, 'XC'),
      (50, 'L'),
      (40, 'XL'),
      (10, 'X'),
      (9, 'IX'),
      (5, 'V'),
      (4, 'IV'),
      (1, 'I'),
    ];
    var rem = number.clamp(1, 3999);
    final out = StringBuffer();
    for (final (v, sym) in pairs) {
      while (rem >= v) {
        out.write(sym);
        rem -= v;
      }
    }
    return out.toString();
  }

  static String _toChinese(int number) {
    const digits = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    if (number < 10) return digits[number];
    if (number == 10) return '十';
    if (number < 20) return '十${digits[number % 10]}';
    if (number < 100) {
      final tens = digits[number ~/ 10];
      final ones = number % 10 == 0 ? '' : digits[number % 10];
      return '$tens十$ones';
    }
    return '$number';
  }
}

/// 在与导出器共享的字体作用域内运行 CSOfficeSDK 原生冷排，采集耗时与逐页统计作为对照基准。
Map<String, Object?> _runSdkBenchmarkInScope({
  required WordDocument document,
  required int scope,
  required int registeredFaces,
  required int rounds,
}) {
  final samplesUs = <int>[];
  LayoutResult? lastResult;
  for (var r = 0; r < rounds; r++) {
    final runtime = tl.TextLayout(tl.FontCollection(scope: scope));
    try {
      final engine = WordLayoutEngine(runtime);
      final watch = Stopwatch()..start();
      lastResult = engine.layout(document);
      watch.stop();
      samplesUs.add(watch.elapsedMicroseconds);
      engine.dispose();
    } finally {
      runtime.dispose();
    }
  }

  samplesUs.sort();
  final medianUs = samplesUs[samplesUs.length ~/ 2];
  final result = lastResult!;
  var totalLines = 0;
  final pageSummaries = <Map<String, Object?>>[];
  for (var i = 0; i < result.pages.length; i++) {
    final page = result.pages[i];
    final counter = _BoxLineCounter();
    counter.visitBoxes(page.children);
    totalLines += counter.lines;
    pageSummaries.add({
      'pageNumber': i + 1,
      'widthPt': page.width,
      'heightPt': page.height,
      'bodyLines': counter.lines,
      'paragraphs': counter.paragraphs,
      'tables': counter.tables,
      'footnotes': page.footnoteBoxes.length,
      'firstText': counter.firstText,
    });
  }

  return {
    'summary': {
      'medianLayoutUs': medianUs,
      'samplesUs': samplesUs,
      'registeredFaces': registeredFaces,
      'pages': result.pages.length,
      'bodyLines': totalLines,
    },
    'pages': pageSummaries,
  };
}

int _registerFontsDirectory(tl.FontStore store, int scope, String fontsDir) {
  var count = 0;
  final manifestFile = File('$fontsDir/fonts_manifest.json');
  if (manifestFile.existsSync()) {
    final decoded = jsonDecode(manifestFile.readAsStringSync());
    final entries = decoded is List
        ? decoded
        : (decoded is Map<String, Object?> && decoded['fonts'] is List ? decoded['fonts'] as List : const []);
    for (final item in entries) {
      if (item is! Map<String, Object?>) continue;
      final rel = (item['file'] ?? item['path']) as String?;
      if (rel == null) continue;
      final path = File('$fontsDir/$rel').existsSync() ? '$fontsDir/$rel' : rel;
      if (!File(path).existsSync()) continue;
      final families = (item['families'] as List?)?.whereType<String>().toList() ?? const <String>[];
      if (families.isEmpty) {
        store.register(tl.FileFontSource(path), family: _inferFamilyFromPath(path), scope: scope).dispose();
        count++;
      } else {
        for (final family in families) {
          store.register(tl.FileFontSource(path), family: family, scope: scope).dispose();
          count++;
        }
      }
    }
    return count;
  }

  for (final entity in Directory(fontsDir).listSync()) {
    if (entity is! File) continue;
    final lower = entity.path.toLowerCase();
    if (lower.endsWith('.ttf') || lower.endsWith('.otf') || lower.endsWith('.ttc')) {
      store.register(tl.FileFontSource(entity.path), family: _inferFamilyFromPath(entity.path), scope: scope).dispose();
      count++;
    }
  }
  return count;
}

String _inferFamilyFromPath(String path) {
  final fileName = path.split(Platform.pathSeparator).last;
  final dot = fileName.lastIndexOf('.');
  final stem = dot > 0 ? fileName.substring(0, dot) : fileName;
  return stem.split('-').first;
}

final class _BoxLineCounter {
  int lines = 0;
  int paragraphs = 0;
  int tables = 0;
  String? firstText;

  void visitBoxes(List<LayoutBox> boxes) {
    for (final box in boxes) {
      if (box is ParagraphLayoutBox) {
        paragraphs++;
        lines += box.lines.length;
        if (firstText == null && box.lines.isNotEmpty) {
          final text = _extractLineText(box.lines.first).trim();
          if (text.isNotEmpty) firstText = text;
        }
      } else if (box is TableLayoutBox) {
        tables++;
        for (final row in box.rows) {
          for (final cell in row.cells) {
            visitBoxes(cell.children);
          }
        }
      }
    }
  }

  static String _extractLineText(tl.LineLayout line) {
    final buf = StringBuffer();
    for (final frag in line.fragments) {
      if (frag is tl.InlineTextFragment) {
        buf.write(frag.displayText.substring(frag.displayStart, frag.displayStart + frag.displayLength));
      }
    }
    return buf.toString();
  }
}
