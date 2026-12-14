/// 将本地 PPTX/PPT 文档解析并经 4 级主题-母版-版式-页面级联决议为 PowerPoint Web 离线排版与矢量渲染引擎模型 JSON。
///
/// 覆盖能力：
/// - 支持 OOXML `.pptx`（`PptxParser`）与二进制 `.ppt`（`PptParser`）
/// - 通过 `SlidePageResolver` 决议 `Theme -> SlideMaster -> SlideLayout -> Slide` 背景、配色图与图层继承
/// - 通过 `GraphicGeometryResolver` 展平 `SlideGroupShape` 与 SmartArt（`SlideDiagramShape`），保留 `a:grpFill` 继承填充与独立 `txXfrm`
/// - 提取内嵌字体（经 `EmbeddedFontDecoder` 解混淆为 SFNT 或直传 TTC）与位图资源（MIME 嗅探 + Data URI）
/// - 决议表格 13 区 conditional style 填充与边框冲突规则
/// - 调用纯 Dart `ChartLayoutEngine` 将 `ChartDocument` 编译为 `Gc2Chart` 矢量 `SceneGraph`
/// - 支持在同一 `FontCollection` 作用域内运行原生 SDK（`SlidePageResolver` + `SlideLayoutCompiler` + `DrawingTextLayout` + `DrawingTableLayout` + `ChartLayoutEngine`）对比耗时
library;

import 'dart:convert';
import 'dart:io';
import 'dart:math' as math;
import 'dart:typed_data';

import 'package:drawingml/chart_layout.dart';
import 'package:drawingml/scene.dart';
import 'package:drawingml/table_layout.dart';
import 'package:drawingml/text_layout.dart';
import 'package:office_presentation/office_presentation.dart';
import 'package:text_layout/text_layout.dart' as tl;

const double _emuPerPt = 12700.0;
const double _pxPerPt = 96.0 / 72.0;

const Map<String, int> _autoNumSchemeToId = <String, int>{
  'alphaLcParenBoth': 0,
  'alphaUcParenBoth': 1,
  'alphaLcParenR': 2,
  'alphaUcParenR': 3,
  'alphaLcPeriod': 4,
  'alphaUcPeriod': 5,
  'arabicParenBoth': 6,
  'arabicParenR': 7,
  'arabicPeriod': 8,
  'arabicPlain': 9,
  'romanLcParenBoth': 10,
  'romanUcParenBoth': 11,
  'romanLcParenR': 12,
  'romanUcParenR': 13,
  'romanLcPeriod': 14,
  'romanUcPeriod': 15,
  'circleNumDbPlain': 16,
  'circleNumWdBlackPlain': 17,
  'circleNumWdWhitePlain': 18,
  'arabicDbPeriod': 19,
  'arabicDbPlain': 20,
  'ea1ChsPeriod': 21,
  'ea1ChsPlain': 22,
  'ea1ChtPeriod': 23,
  'ea1ChtPlain': 24,
  'ea1JpnChsDbPeriod': 25,
  'ea1JpnKorPlain': 26,
  'ea1JpnKorPeriod': 27,
  'arabic1Minus': 28,
  'arabic2Minus': 29,
  'hebrew2Minus': 30,
  'thaiAlphaPeriod': 31,
  'thaiAlphaParenR': 32,
  'thaiAlphaParenBoth': 33,
  'thaiNumPeriod': 34,
  'thaiNumParenR': 35,
  'thaiNumParenBoth': 36,
  'hindiAlphaPeriod': 37,
  'hindiNumPeriod': 38,
  'hindiNumParenR': 39,
  'hindiAlpha1Period': 40,
};

Future<void> main(List<String> args) async {
  final options = _CliOptions.parse(args);
  if (options == null) {
    _printUsage();
    exitCode = 64;
    return;
  }

  final fileBytes = await File(options.inputPath).readAsBytes();
  final parseWatch = Stopwatch()..start();
  final isBinaryPpt = _isOleCfb(fileBytes) || options.inputPath.toLowerCase().endsWith('.ppt');
  final PresentationReadResult readResult =
      isBinaryPpt ? await PptParser().parseFromBytes(fileBytes) : await PptxParser().parseFromBytes(fileBytes);
  parseWatch.stop();

  final document = readResult.document;
  final store = tl.FontStore.instance;
  final fontScope = store.openScope();
  var registeredFaces = 0;

  try {
    if (options.fontsDir != null && Directory(options.fontsDir!).existsSync()) {
      registeredFaces += _registerFontsDirectory(store, fontScope, options.fontsDir!);
    }
    final fallbackFontPath = _resolveDefaultFallbackFont(options.fallbackFont);
    if (fallbackFontPath != null) {
      final family = _inferFamilyFromPath(fallbackFontPath);
      store.register(tl.FileFontSource(fallbackFontPath), family: family, scope: fontScope).dispose();
      registeredFaces++;
    }

    final exportedFonts = <Map<String, Object?>>[];
    if (!options.skipEmbeddedFonts) {
      for (final font in document.embeddedFonts.fonts) {
        final baseFamily = font.typeface?.trim();
        if (baseFamily == null || baseFamily.isEmpty) continue;
        for (final entry in font.faces.entries) {
          final face = entry.value;
          final partId = face.partId;
          if (!face.isResolved || partId == null) continue;
          final rawBytes = readResult.embeddedFontBytes[partId];
          if (rawBytes == null || rawBytes.isEmpty) continue;
          final decoded = _decodeEmbeddedSfntBytes(
            rawBytes,
            partPath: face.partPath ?? partId.value,
            contentType: face.contentType,
            fontKey: face.fontKey,
          );
          if (decoded == null || decoded.isEmpty) continue;
          store.register(tl.MemoryFontSource(decoded), family: baseFamily, scope: fontScope).dispose();
          registeredFaces++;
          exportedFonts.add({
            'family': baseFamily,
            'style': entry.key.name,
            'byteLength': decoded.length,
            'base64': base64Encode(decoded),
          });
        }
      }
    }

    final selectedDescriptors = _selectSlides(document.catalog.visibleSlides, options);
    final fontCollection = tl.FontCollection(scope: fontScope);
    final exporter = _PptWebModelExporter(
      readResult: readResult,
      defaultFontFamily: options.defaultFontFamily,
      embedImages: options.embedImages,
      renderCharts: options.renderCharts,
      fontCollection: fontCollection,
    );

    final exportWatch = Stopwatch()..start();
    final modelJson = exporter.exportDocument(
      sourcePath: options.inputPath,
      formatName: isBinaryPpt ? 'ppt' : 'pptx',
      descriptors: selectedDescriptors,
      embeddedFonts: exportedFonts,
      parseUs: parseWatch.elapsedMicroseconds,
    );
    exportWatch.stop();

    final meta = modelJson['meta'] as Map<String, Object?>;
    meta['modelExportUs'] = exportWatch.elapsedMicroseconds;
    meta['registeredSdkFaces'] = registeredFaces;

    final outFile = File(options.outputPath);
    await outFile.parent.create(recursive: true);
    await outFile.writeAsString(jsonEncode(modelJson));

    Map<String, Object?>? sdkSummary;
    if (options.runSdk || options.sdkOutPath != null) {
      sdkSummary = _runSdkBenchmarkInScope(
        document: document,
        descriptors: selectedDescriptors,
        fonts: fontCollection,
        registeredFaces: registeredFaces,
        rounds: options.rounds,
      );
      if (options.sdkOutPath != null) {
        final sdkFile = File(options.sdkOutPath!);
        await sdkFile.parent.create(recursive: true);
        await sdkFile.writeAsString(const JsonEncoder.withIndent('  ').convert(sdkSummary));
      }
    }

    final slidesList = modelJson['slides'] as List<Object?>;
    stdout.writeln(
      jsonEncode({
        'input': options.inputPath,
        'modelOut': options.outputPath,
        'sdkParseUs': parseWatch.elapsedMicroseconds,
        'modelExportUs': exportWatch.elapsedMicroseconds,
        'slides': slidesList.length,
        'embeddedFonts': exportedFonts.length,
        'resources': (modelJson['resources'] as Map<String, Object?>).length,
        if (sdkSummary != null) 'sdk': sdkSummary['summary'],
      }),
    );
  } finally {
    store.closeScope(fontScope);
  }
}

void _printUsage() {
  stderr.writeln(
    '用法: dart run ms-office/ppt/export_pptx_model.dart '
    '--input <PPTX/PPT路径> --out <模型JSON路径> '
    '[--fonts-dir <字体目录>] [--fallback-font <TTF路径>] '
    '[--default-font <缺省字体名>] [--embed-images] [--render-charts] '
    '[--no-embedded-fonts] [--slides <1,2,...>] [--max-slides <N>] '
    '[--run-sdk] [--sdk-out <SDK结果JSON路径>] [--rounds <轮数>]',
  );
}

final class _CliOptions {
  const _CliOptions({
    required this.inputPath,
    required this.outputPath,
    this.fontsDir,
    this.fallbackFont,
    this.defaultFontFamily = 'Calibri',
    this.embedImages = false,
    this.renderCharts = false,
    this.skipEmbeddedFonts = false,
    this.slideNumbers,
    this.maxSlides = 0,
    this.runSdk = false,
    this.sdkOutPath,
    this.rounds = 3,
  });

  final String inputPath;
  final String outputPath;
  final String? fontsDir;
  final String? fallbackFont;
  final String defaultFontFamily;
  final bool embedImages;
  final bool renderCharts;
  final bool skipEmbeddedFonts;
  final Set<int>? slideNumbers;
  final int maxSlides;
  final bool runSdk;
  final String? sdkOutPath;
  final int rounds;

  static _CliOptions? parse(List<String> args) {
    String? inputPath;
    String? outputPath;
    String? fontsDir;
    String? fallbackFont;
    var defaultFontFamily = 'Calibri';
    var embedImages = false;
    var renderCharts = false;
    var skipEmbeddedFonts = false;
    Set<int>? slideNumbers;
    var maxSlides = 0;
    var runSdk = false;
    String? sdkOutPath;
    var rounds = 3;

    for (var i = 0; i < args.length; i++) {
      final arg = args[i];
      if (arg == '--embed-images') {
        embedImages = true;
        continue;
      }
      if (arg == '--render-charts') {
        renderCharts = true;
        continue;
      }
      if (arg == '--no-embedded-fonts') {
        skipEmbeddedFonts = true;
        continue;
      }
      if (arg == '--run-sdk') {
        runSdk = true;
        continue;
      }
      if (i + 1 >= args.length) return null;
      final value = args[++i];
      switch (arg) {
        case '--input':
          inputPath = value;
        case '--out':
          outputPath = value;
        case '--fonts-dir':
          fontsDir = value;
        case '--fallback-font':
          fallbackFont = value;
        case '--default-font':
          defaultFontFamily = value;
        case '--slides':
          final parsed = <int>{};
          for (final tok in value.split(',')) {
            final n = int.tryParse(tok.trim());
            if (n != null && n > 0) parsed.add(n);
          }
          slideNumbers = parsed;
        case '--max-slides':
          maxSlides = math.max(0, int.tryParse(value) ?? 0);
        case '--sdk-out':
          sdkOutPath = value;
        case '--rounds':
          rounds = math.max(1, int.tryParse(value) ?? 3);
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
      slideNumbers: slideNumbers,
      maxSlides: maxSlides,
      runSdk: runSdk,
      sdkOutPath: sdkOutPath,
      rounds: rounds,
    );
  }
}

List<SlideDescriptor> _selectSlides(List<SlideDescriptor> visibleSlides, _CliOptions options) {
  Iterable<SlideDescriptor> result = visibleSlides;
  if (options.slideNumbers != null && options.slideNumbers!.isNotEmpty) {
    result = result.where((s) => options.slideNumbers!.contains(s.index + 1));
  }
  if (options.maxSlides > 0) {
    result = result.take(options.maxSlides);
  }
  return result.toList(growable: false);
}

String? _resolveDefaultFallbackFont(String? explicitPath) {
  if (explicitPath != null && File(explicitPath).existsSync()) return explicitPath;
  const candidates = <String>[
    'ms-office/word/DejaVuSans.ttf',
    '/System/Library/Fonts/Supplemental/Arial.ttf',
  ];
  for (final path in candidates) {
    if (File(path).existsSync()) return path;
  }
  return null;
}

int _registerFontsDirectory(tl.FontStore store, int scope, String dirPath) {
  var count = 0;
  for (final entry in Directory(dirPath).listSync()) {
    if (entry is! File) continue;
    final lower = entry.path.toLowerCase();
    if (!lower.endsWith('.ttf') && !lower.endsWith('.otf') && !lower.endsWith('.ttc')) continue;
    final family = _inferFamilyFromPath(entry.path);
    store.register(tl.FileFontSource(entry.path), family: family, scope: scope).dispose();
    count++;
  }
  return count;
}

String _inferFamilyFromPath(String path) {
  var name = path.split('/').last.split('\\').last;
  final dot = name.lastIndexOf('.');
  if (dot > 0) name = name.substring(0, dot);
  for (final suffix in ['-Regular', ' Regular', '-BoldItalic', '-Bold', '-Italic', '_Regular', '_Bold']) {
    if (name.endsWith(suffix)) {
      name = name.substring(0, name.length - suffix.length);
      break;
    }
  }
  return name;
}

Uint8List? _decodeEmbeddedSfntBytes(
  Uint8List rawBytes, {
  required String partPath,
  String? contentType,
  String? fontKey,
}) {
  if (_hasTtcMagic(rawBytes)) return rawBytes;
  final res = tl.EmbeddedFontDecoder.decode(
    rawBytes,
    partPath: partPath,
    contentType: contentType,
    fontKey: fontKey,
  );
  if (res is tl.EmbeddedFontDecoded) {
    return res.bytes;
  }
  return _hasSfntOrTtcMagic(rawBytes) ? rawBytes : null;
}

bool _isOleCfb(Uint8List b) => b.length >= 4 && b[0] == 0xD0 && b[1] == 0xCF && b[2] == 0x11 && b[3] == 0xE0;

bool _hasTtcMagic(Uint8List b) => b.length >= 12 && b[0] == 0x74 && b[1] == 0x74 && b[2] == 0x63 && b[3] == 0x66;

bool _hasSfntOrTtcMagic(Uint8List b) {
  if (b.length < 12) return false;
  if (_hasTtcMagic(b)) return true;
  if (b[0] == 0x00 && b[1] == 0x01 && b[2] == 0x00 && b[3] == 0x00) return true;
  if (b[0] == 0x4F && b[1] == 0x54 && b[2] == 0x54 && b[3] == 0x4F) return true; // OTTO
  if (b[0] == 0x74 && b[1] == 0x72 && b[2] == 0x75 && b[3] == 0x65) return true; // true
  return false;
}

final class _PptWebModelExporter {
  _PptWebModelExporter({
    required this.readResult,
    required this.defaultFontFamily,
    required this.embedImages,
    required this.renderCharts,
    required this.fontCollection,
  });

  final PresentationReadResult readResult;
  final String defaultFontFamily;
  final bool embedImages;
  final bool renderCharts;
  final tl.FontCollection fontCollection;

  final Map<String, Map<String, Object?>> _resources = <String, Map<String, Object?>>{};
  final Set<String> _attemptedResources = <String>{};
  final Set<String> _fontFamilies = <String>{};

  Map<String, Object?> exportDocument({
    required String sourcePath,
    required String formatName,
    required List<SlideDescriptor> descriptors,
    required List<Map<String, Object?>> embeddedFonts,
    required int parseUs,
  }) {
    final doc = readResult.document;
    const resolver = SlidePageResolver();
    final widthPt = doc.catalog.slideWidth.toPt();
    final heightPt = doc.catalog.slideHeight.toPt();

    final slidesJson = <Map<String, Object?>>[];
    for (final desc in descriptors) {
      final page = resolver.resolve(document: doc, slideId: desc.id, inputRevision: 0);
      final displayedSlideNo = doc.catalog.firstSlideNumber + desc.index;
      final shapesJson = <Map<String, Object?>>[];
      for (final shape in page.shapes) {
        final exported = _exportPageShape(
          shape,
          slideNumberText: '$displayedSlideNo',
          slideSizePt: page.pageSize,
        );
        if (exported != null) shapesJson.add(exported);
      }
      final bgFill = page.background.fill;
      final bgJson =
          bgFill != null ? _encodeSlideFill(bgFill, page.pageSize) : {'kind': 'solid', 'colorArgb': 0xFFFFFFFF};
      slidesJson.add({
        'slideId': desc.id.value,
        'index': desc.index,
        'slideNumber': displayedSlideNo,
        'background': bgJson,
        'shapes': shapesJson,
      });
    }

    _fontFamilies.add(defaultFontFamily);

    return {
      'schema': 'ppt-web-layout-model/1',
      'meta': {
        'sourcePath': sourcePath,
        'format': formatName,
        'sdkParseUs': parseUs,
        'firstSlideNumber': doc.catalog.firstSlideNumber,
        'requestedFonts': _fontFamilies.toList()..sort(),
      },
      'slideSize': {
        'widthPt': widthPt,
        'heightPt': heightPt,
        'widthEmu': (widthPt * _emuPerPt).round(),
        'heightEmu': (heightPt * _emuPerPt).round(),
        'widthPx': widthPt * _pxPerPt,
        'heightPx': heightPt * _pxPerPt,
      },
      'embeddedFonts': embeddedFonts,
      'resources': _resources,
      'slides': slidesJson,
    };
  }

  Map<String, Object?>? _exportPageShape(
    SlidePageShape shape, {
    required String slideNumberText,
    required GraphicSize slideSizePt,
  }) {
    switch (shape) {
      case SlidePageGroup(:final children):
        final exportedChildren = <Map<String, Object?>>[];
        for (final child in children) {
          final exported = _exportPageShape(
            child,
            slideNumberText: slideNumberText,
            slideSizePt: slideSizePt,
          );
          if (exported != null) exportedChildren.add(exported);
        }
        return {
          'kind': 'group',
          'id': shape.instanceId.value,
          'sourceId': shape.sourceId.value,
          'layerId': shape.layerId.value,
          'children': exportedChildren,
        };

      case SlidePageTable(:final tableDocument):
        final space = _computeLeafSpace(shape.authoredShape, null, shape.localToSlide);
        return _exportTable(
          shape: shape,
          tableDoc: tableDocument,
          sizePt: space.sizePt,
          residualPt: space.residualPt,
          slideNumberText: slideNumberText,
        );

      case SlidePageChart(:final chartDocument):
        final space = _computeLeafSpace(shape.authoredShape, null, shape.localToSlide);
        return _exportChart(
          shape: shape,
          chartDoc: chartDocument,
          sizePt: space.sizePt,
          residualPt: space.residualPt,
        );

      case SlidePageGraphic(:final graphic, :final compensateTextFlipH):
        final space = _computeLeafSpace(shape.authoredShape, graphic, shape.localToSlide);
        return _exportGraphicLeaf(
          shape: shape,
          graphic: graphic,
          leafSizePt: space.sizePt,
          outerResidualPt: space.residualPt,
          compensateTextFlipH: compensateTextFlipH,
          slideNumberText: slideNumberText,
        );
    }
  }

  Map<String, Object?>? _exportGraphicLeaf({
    required SlidePageGraphic shape,
    required GraphicNode graphic,
    required GraphicSize leafSizePt,
    required AffineTransform2D outerResidualPt,
    required bool compensateTextFlipH,
    required String slideNumberText,
  }) {
    if (graphic.hidden || leafSizePt.width <= 0 || leafSizePt.height <= 0) {
      return null;
    }
    final useBackgroundFill =
        shape.authoredShape is SlideAutoShape && (shape.authoredShape as SlideAutoShape).useBackgroundFill;
    final isDiagram = shape.authoredShape is SlideDiagramShape;

    if (graphic is! GraphicGroupNode && graphic is! GraphicConnectorNode) {
      return _exportResolvedGraphicNode(
        instanceId: shape.instanceId.value,
        sourceId: shape.sourceId.value,
        name: shape.authoredShape.name,
        node: graphic,
        widthPt: leafSizePt.width,
        heightPt: leafSizePt.height,
        residualPt: outerResidualPt,
        inheritedGroupFill: null,
        compensateTextFlipH: compensateTextFlipH,
        useBackgroundFill: useBackgroundFill,
        isDiagram: isDiagram,
        slideNumberText: slideNumberText,
      );
    }

    final groupFillByNodeId = <GraphicNodeId, GraphicFill>{};
    _collectInheritedGroupFills(graphic, null, groupFillByNodeId);

    final resolvedList = const GraphicGeometryResolver().resolve(
      graphic,
      targetWidth: leafSizePt.width,
      targetHeight: leafSizePt.height,
      includeGroups: false,
    );
    if (resolvedList.isEmpty) return null;

    final childrenJson = <Map<String, Object?>>[];
    for (var i = 0; i < resolvedList.length; i++) {
      final resolved = resolvedList[i];
      final node = resolved.element;
      if (node.hidden) continue;
      final unitToSlide = outerResidualPt.multiplied(resolved.transform);
      final elemW =
          unitToSlide.scaleX > 1e-6 ? unitToSlide.scaleX : (node is GraphicConnectorNode ? 0.0 : leafSizePt.width);
      final elemH =
          unitToSlide.scaleY > 1e-6 ? unitToSlide.scaleY : (node is GraphicConnectorNode ? 0.0 : leafSizePt.height);
      final residual = unitToSlide.multiplied(
        AffineTransform2D.scale(elemW > 1e-6 ? 1.0 / elemW : 1.0, elemH > 1e-6 ? 1.0 / elemH : 1.0),
      );
      final det = residual.a * residual.d - residual.b * residual.c;
      final childFlipCompensate = det < 0;
      final exported = _exportResolvedGraphicNode(
        instanceId: resolvedList.length == 1 ? shape.instanceId.value : '${shape.instanceId.value}#$i',
        sourceId: shape.sourceId.value,
        name: shape.authoredShape.name,
        node: node,
        widthPt: elemW,
        heightPt: elemH,
        residualPt: residual,
        inheritedGroupFill: groupFillByNodeId[node.id],
        compensateTextFlipH: resolvedList.length == 1 ? compensateTextFlipH : childFlipCompensate,
        useBackgroundFill: useBackgroundFill && resolvedList.length == 1,
        isDiagram: isDiagram,
        slideNumberText: slideNumberText,
      );
      if (exported != null) childrenJson.add(exported);
    }

    if (childrenJson.length == 1 && !isDiagram && graphic is! GraphicGroupNode) {
      return childrenJson.single;
    }
    return {
      'kind': isDiagram ? 'smartArt' : 'group',
      'id': shape.instanceId.value,
      'sourceId': shape.sourceId.value,
      'layerId': shape.layerId.value,
      'children': childrenJson,
    };
  }

  Map<String, Object?>? _exportResolvedGraphicNode({
    required String instanceId,
    required String sourceId,
    required String? name,
    required GraphicNode node,
    required double widthPt,
    required double heightPt,
    required AffineTransform2D residualPt,
    required GraphicFill? inheritedGroupFill,
    required bool compensateTextFlipH,
    required bool useBackgroundFill,
    required bool isDiagram,
    required String slideNumberText,
  }) {
    final xformJson =
        _encodeTransform2D(widthPt: widthPt, heightPt: heightPt, residualPt: residualPt, authored: node.transform);

    switch (node) {
      case GraphicShapeNode():
        final effectiveFill = node.fillSource == GraphicFillSource.group ? inheritedGroupFill : node.style.fill;
        final sizeEmuW = math.max(1.0, widthPt * _emuPerPt);
        final sizeEmuH = math.max(1.0, heightPt * _emuPerPt);
        final geomJson = _encodeGeometry(node.geometry,
            widthPt: widthPt, heightPt: heightPt, widthEmu: sizeEmuW, heightEmu: sizeEmuH);
        final textBodyJson = node.textBody.hasRenderableContent
            ? _encodeTextBody(node.textBody, node.textBoxStyle, slideNumberText: slideNumberText)
            : null;
        return {
          'kind': 'shape',
          'id': instanceId,
          'sourceId': sourceId,
          if (name != null) 'name': name,
          if (node.provenance?.diagramTextId != null) 'smartArtModelId': node.provenance!.diagramTextId,
          if (useBackgroundFill) 'useBackgroundFill': true,
          if (isDiagram) 'isSmartArtChild': true,
          'transform': xformJson,
          'geometry': geomJson,
          'style': _encodeGraphicStyle(node.style, overrideFill: effectiveFill, sizePt: GraphicSize(widthPt, heightPt)),
          'compensateTextFlipH': compensateTextFlipH,
          if (node.textTransform != null)
            'textTransform': [
              node.textTransform!.a,
              node.textTransform!.b,
              node.textTransform!.c,
              node.textTransform!.d,
              node.textTransform!.tx,
              node.textTransform!.ty,
            ],
          if (textBodyJson != null) 'textBoxStyle': _encodeTextBoxStyle(node.textBoxStyle),
          if (textBodyJson != null) 'textBody': textBodyJson,
        };

      case GraphicConnectorNode():
        final sizeEmuW = widthPt * _emuPerPt;
        final sizeEmuH = heightPt * _emuPerPt;
        return {
          'kind': 'connector',
          'id': instanceId,
          'sourceId': sourceId,
          if (name != null) 'name': name,
          'transform': xformJson,
          'geometry': _encodeGeometry(
            node.geometry,
            widthPt: math.max(widthPt, 0.001),
            heightPt: math.max(heightPt, 0.001),
            widthEmu: math.max(sizeEmuW, 1.0),
            heightEmu: math.max(sizeEmuH, 1.0),
          ),
          'style': {
            if (node.stroke != null) 'stroke': _encodeStroke(node.stroke!),
          },
        };

      case GraphicPictureNode():
        final resourceKey = _ensureGraphicResource(node.resourceId.value);
        final sizeEmuW = math.max(1.0, widthPt * _emuPerPt);
        final sizeEmuH = math.max(1.0, heightPt * _emuPerPt);
        return {
          'kind': 'picture',
          'id': instanceId,
          'sourceId': sourceId,
          if (name != null) 'name': name,
          'transform': xformJson,
          if (resourceKey != null) 'resourceKey': resourceKey,
          'resourceId': node.resourceId.value,
          'crop': {
            'left': node.crop.left,
            'top': node.crop.top,
            'right': node.crop.right,
            'bottom': node.crop.bottom,
          },
          'fillRect': {
            'left': node.placement.fillRect.left,
            'top': node.placement.fillRect.top,
            'right': node.placement.fillRect.right,
            'bottom': node.placement.fillRect.bottom,
          },
          'opacity': node.opacity,
          'geometry': _encodeGeometry(
            node.geometry,
            widthPt: widthPt,
            heightPt: heightPt,
            widthEmu: sizeEmuW,
            heightEmu: sizeEmuH,
          ),
          'style': _encodeGraphicStyle(node.style, sizePt: GraphicSize(widthPt, heightPt)),
        };

      case GraphicChartReferenceNode() || GraphicGroupNode():
        return null;
    }
  }

  Map<String, Object?> _exportTable({
    required SlidePageTable shape,
    required GraphicTableDocument tableDoc,
    required GraphicSize sizePt,
    required AffineTransform2D residualPt,
    required String slideNumberText,
  }) {
    const resolver = GraphicTableStyleResolver();
    final xformJson = _encodeTransform2D(
      widthPt: sizePt.width,
      heightPt: sizePt.height,
      residualPt: residualPt,
      authored: tableDoc.rootTransform,
    );
    final styleBackground =
        tableDoc.effectiveStyle?.backgroundFill ?? const GraphicTableValue<GraphicFill>.unspecified();
    final bgFill = styleBackground.overlay(tableDoc.backgroundFill).value;

    final rowsJson = <Map<String, Object?>>[];
    for (final row in tableDoc.rows) {
      final cellsJson = <Map<String, Object?>>[];
      for (final cell in row.cells) {
        final resolved = resolver.resolve(tableDoc, cell);
        final resolvedBorders = _resolveCellBorders(tableDoc, cell, resolver);
        final defaults = resolved.text;
        final defaultRunStyle = GraphicTextRunStyle(
          fontFamily: defaults.fontFamily,
          fontSize: defaults.fontSize,
          fontWeight: defaults.bold == true ? GraphicFontWeight.bold : null,
          fontStyle: defaults.italic == true ? GraphicFontStyle.italic : null,
          color: defaults.color,
          underline: defaults.underline,
          strikethrough: defaults.strikethrough,
        );
        final textBodyJson = cell.textBody.hasRenderableContent
            ? _encodeTextBody(
                cell.textBody,
                cell.textBoxStyle,
                slideNumberText: slideNumberText,
                inheritedRunDefaults: defaultRunStyle,
              )
            : null;
        cellsJson.add({
          'rowIndex': cell.rowIndex,
          'colIndex': cell.columnIndex,
          'rowSpan': cell.rowSpan,
          'colSpan': cell.columnSpan,
          'hMerge': cell.horizontalMergeContinuation,
          'vMerge': cell.verticalMergeContinuation,
          'marginsEmu': {
            'left': (cell.textBoxStyle.insetLeft * _emuPerPt).round(),
            'top': (cell.textBoxStyle.insetTop * _emuPerPt).round(),
            'right': (cell.textBoxStyle.insetRight * _emuPerPt).round(),
            'bottom': (cell.textBoxStyle.insetBottom * _emuPerPt).round(),
          },
          'verticalAnchor': cell.textBoxStyle.verticalAnchor.name,
          'direction': cell.textBoxStyle.direction.name,
          if (resolved.fill.value != null)
            'fill': _encodeGraphicFill(resolved.fill.value!, GraphicSize(sizePt.width, sizePt.height)),
          'borders': {
            if (resolvedBorders.top.value != null) 'top': _encodeStroke(resolvedBorders.top.value!),
            if (resolvedBorders.bottom.value != null) 'bottom': _encodeStroke(resolvedBorders.bottom.value!),
            if (resolvedBorders.left.value != null) 'left': _encodeStroke(resolvedBorders.left.value!),
            if (resolvedBorders.right.value != null) 'right': _encodeStroke(resolvedBorders.right.value!),
            if (resolvedBorders.diagonalDown.value != null)
              'diagDown': _encodeStroke(resolvedBorders.diagonalDown.value!),
            if (resolvedBorders.diagonalUp.value != null) 'diagUp': _encodeStroke(resolvedBorders.diagonalUp.value!),
          },
          'textBoxStyle': _encodeTextBoxStyle(cell.textBoxStyle),
          if (textBodyJson != null) 'textBody': textBodyJson,
        });
      }
      rowsJson.add({
        'index': row.index,
        'heightEmu': (row.height * _emuPerPt).round(),
        'cells': cellsJson,
      });
    }

    return {
      'kind': 'table',
      'id': shape.instanceId.value,
      'sourceId': shape.sourceId.value,
      'transform': xformJson,
      'tableWidthEmu': (tableDoc.size.width * _emuPerPt).round(),
      'tableHeightEmu': (tableDoc.size.height * _emuPerPt).round(),
      'rightToLeft': tableDoc.rightToLeft,
      if (bgFill != null) 'backgroundFill': _encodeGraphicFill(bgFill, sizePt),
      'columns': [for (final c in tableDoc.columns) (c.width * _emuPerPt).round()],
      'rows': rowsJson,
    };
  }

  Map<String, Object?> _exportChart({
    required SlidePageChart shape,
    required ChartDocument chartDoc,
    required GraphicSize sizePt,
    required AffineTransform2D residualPt,
  }) {
    final xformJson = _encodeTransform2D(
      widthPt: sizePt.width,
      heightPt: sizePt.height,
      residualPt: residualPt,
    );
    Map<String, Object?>? sceneGraph;
    if (renderCharts && sizePt.width > 0 && sizePt.height > 0) {
      try {
        final drawingScene = ChartLayoutEngine(fontCollection).layout(chartDoc, viewport: sizePt);
        final clipRects = <Map<String, Object?>>[];
        final rootChildren = _convertDrawingCommandsToGc2(
          drawingScene.commands,
          outClipRects: clipRects,
        );
        sceneGraph = {
          'size': {
            'width': sizePt.width * _pxPerPt,
            'height': sizePt.height * _pxPerPt,
          },
          'borderWidth': 0,
          'clipRects': clipRects,
          'root': {
            'id': 'chart-${chartDoc.id}',
            'children': rootChildren,
          },
        };
      } on Object {
        sceneGraph = null;
      }
    }

    return {
      'kind': 'chart',
      'id': shape.instanceId.value,
      'sourceId': shape.sourceId.value,
      'chartId': chartDoc.id,
      'transform': xformJson,
      if (sceneGraph != null) 'sceneGraph': sceneGraph,
      'interactivity': {
        'plotCount': chartDoc.plots.length,
        'plotKinds': [for (final p in chartDoc.plots) p.kind.value],
      },
    };
  }

  List<Map<String, Object?>> _convertDrawingCommandsToGc2(
    Iterable<DrawingCommand> commands, {
    required List<Map<String, Object?>> outClipRects,
  }) {
    final out = <Map<String, Object?>>[];
    for (final cmd in commands) {
      if (cmd.hidden) continue;
      final combined = cmd.paintTransform.multiplied(cmd.transform);
      switch (cmd) {
        case DrawingGroup(:final children, :final clipRects):
          int? clipIdx;
          if (clipRects.isNotEmpty) {
            var left = double.negativeInfinity;
            var top = double.negativeInfinity;
            var right = double.infinity;
            var bottom = double.infinity;
            for (final r in clipRects) {
              final p0 = combined.transformPoint(r.topLeft);
              final p1 = combined.transformPoint(r.bottomRight);
              left = math.max(left, math.min(p0.x, p1.x) * _pxPerPt);
              top = math.max(top, math.min(p0.y, p1.y) * _pxPerPt);
              right = math.min(right, math.max(p0.x, p1.x) * _pxPerPt);
              bottom = math.min(bottom, math.max(p0.y, p1.y) * _pxPerPt);
            }
            if (right > left && bottom > top) {
              clipIdx = outClipRects.length;
              outClipRects.add({'left': left, 'top': top, 'right': right, 'bottom': bottom});
            }
          }
          final childElems = _convertDrawingCommandsToGc2(children, outClipRects: outClipRects);
          out.add({
            'id': cmd.id.value,
            if (clipIdx != null) 'format': {'clipRectIndex': clipIdx},
            'children': childElems,
          });

        case DrawingPath(:final path, :final fill, :final stroke, :final opacity, :final dashPattern):
          final fmt = _encodeGc2Format(
            fill: path.fill ? fill : null,
            fillMode: path.fillMode,
            stroke: path.stroke ? stroke : null,
            dashPattern: dashPattern,
            opacity: opacity,
          );
          if (fmt == null) continue;
          final ops = _convertGraphicPathToGc2Ops(
            path,
            combined,
            filled: fmt['fill'] != null,
          );
          if (ops.isEmpty) continue;
          out.add({
            'id': cmd.id.value,
            'format': fmt,
            'geometry': ops,
          });

        case DrawingRadialPath(:final path, :final colors, :final stops):
          if (colors.isEmpty) continue;
          final fmt = <String, Object?>{
            'fill': {
              'shade': {
                'center': {'x': 0.5, 'y': 0.5}
              },
              'stops': [
                for (var i = 0; i < colors.length; i++)
                  {
                    'pos': i < stops.length ? stops[i] : i / math.max(1, colors.length - 1),
                    'color': _cssRgba(colors[i]),
                  },
              ],
            },
          };
          final ops = _convertGraphicPathToGc2Ops(path, combined, filled: true);
          if (ops.isEmpty) continue;
          out.add({
            'id': cmd.id.value,
            'format': fmt,
            'geometry': ops,
          });

        case DrawingText(:final layout):
          final labels = _convertDrawingTextToGc2Elements(cmd.id.value, layout, cmd.paintTransform);
          out.addAll(labels);

        case DrawingResourceChoice(:final resourceId, :final available, :final missing):
          final resKey = _ensureGraphicResource(resourceId.value);
          out.addAll(_convertDrawingCommandsToGc2(resKey != null ? available : missing, outClipRects: outClipRects));

        case DrawingPicture() || DrawingHostedContent():
          break;
      }
    }
    return out;
  }

  Map<String, Object?>? _encodeGc2Format({
    GraphicFill? fill,
    GraphicPathFillMode fillMode = GraphicPathFillMode.normal,
    GraphicStroke? stroke,
    List<double>? dashPattern,
    double opacity = 1.0,
  }) {
    final shade = switch (fillMode) {
      GraphicPathFillMode.darken => 0.6,
      GraphicPathFillMode.darkenLess => 0.8,
      GraphicPathFillMode.lighten => 1.4,
      GraphicPathFillMode.lightenLess => 1.2,
      GraphicPathFillMode.normal || GraphicPathFillMode.none => 1.0,
    };
    Map<String, Object?>? fillJson;
    if (fill is GraphicSolidFill && fill.color.alpha > 0) {
      final adjusted = _shadeColor(fill.color, shade, opacityScale: opacity);
      fillJson = {'color': _cssRgba(adjusted)};
    } else if (fill is GraphicPatternFill && fill.foregroundColor.alpha > 0) {
      fillJson = {'color': _cssRgba(_shadeColor(fill.foregroundColor, shade, opacityScale: opacity))};
    } else if (fill is GraphicGradientFill && fill.stops.isNotEmpty) {
      fillJson = {
        'shade': fill.kind == GraphicGradientKind.radial
            ? {
                'center': {'x': 0.5, 'y': 0.5}
              }
            : {'angle': fill.angle},
        'stops': [
          for (final st in fill.stops)
            {
              'pos': st.position.clamp(0.0, 1.0),
              'color': _cssRgba(_shadeColor(st.color, shade, opacityScale: opacity))
            },
        ],
      };
    }

    Map<String, Object?>? lineJson;
    if (stroke != null && stroke.width > 0 && stroke.color.alpha > 0) {
      lineJson = {
        'fill': {'color': _cssRgba(_shadeColor(stroke.color, 1.0, opacityScale: opacity))},
        'thickness': stroke.width * _pxPerPt,
        'capType': switch (stroke.cap) {
          GraphicStrokeCap.flat => 0,
          GraphicStrokeCap.square => 1,
          GraphicStrokeCap.round => 2,
        },
        'joinType': switch (stroke.join) {
          GraphicStrokeJoin.round => 0,
          GraphicStrokeJoin.bevel => 1,
          GraphicStrokeJoin.miter => 2,
        },
        if (stroke.dash != null) 'dashStyle': stroke.dash,
        if (dashPattern != null && dashPattern.isNotEmpty) 'dashPatternPx': [for (final v in dashPattern) v * _pxPerPt],
      };
    }
    if (fillJson == null && lineJson == null) return null;
    return {
      if (fillJson != null) 'fill': fillJson,
      if (lineJson != null) 'line': lineJson,
    };
  }

  List<Map<String, Object?>> _convertGraphicPathToGc2Ops(
    GraphicPath path,
    AffineTransform2D transform, {
    required bool filled,
  }) {
    if (path.commands.isEmpty) return const [];
    final sx = path.width > 0 ? 1.0 / path.width : 1.0;
    final sy = path.height > 0 ? 1.0 / path.height : 1.0;
    final ops = <Map<String, Object?>>[
      {'op': 0}, // BeginGeometry
      {'op': 2, 'fillMode': path.fillRule == GraphicPathFillRule.evenOdd ? 0 : 1},
    ];
    var inFigure = false;
    var curX = 0.0;
    var curY = 0.0;

    for (final cmd in path.commands) {
      switch (cmd) {
        case GraphicMoveTo(:final x, :final y):
          if (inFigure) ops.add({'op': 5, 'closed': false});
          curX = x * sx;
          curY = y * sy;
          final pt = transform.transformPoint(GraphicPoint(curX, curY));
          ops.add({
            'op': 4,
            'startPoint': {'x': pt.x * _pxPerPt, 'y': pt.y * _pxPerPt},
            'filled': filled,
          });
          inFigure = true;
        case GraphicLineTo(:final x, :final y):
          if (!inFigure) continue;
          curX = x * sx;
          curY = y * sy;
          final pt = transform.transformPoint(GraphicPoint(curX, curY));
          ops.add({
            'op': 6,
            'points': [
              {'x': pt.x * _pxPerPt, 'y': pt.y * _pxPerPt},
            ],
          });
        case GraphicQuadraticTo(:final x1, :final y1, :final x2, :final y2):
          if (!inFigure) continue;
          final q1x = x1 * sx;
          final q1y = y1 * sy;
          final q2x = x2 * sx;
          final q2y = y2 * sy;
          final c1 = transform
              .transformPoint(GraphicPoint(curX + (2.0 / 3.0) * (q1x - curX), curY + (2.0 / 3.0) * (q1y - curY)));
          final c2 =
              transform.transformPoint(GraphicPoint(q2x + (2.0 / 3.0) * (q1x - q2x), q2y + (2.0 / 3.0) * (q1y - q2y)));
          curX = q2x;
          curY = q2y;
          final end = transform.transformPoint(GraphicPoint(curX, curY));
          ops.add({
            'op': 7,
            'points': [
              {'x': c1.x * _pxPerPt, 'y': c1.y * _pxPerPt},
              {'x': c2.x * _pxPerPt, 'y': c2.y * _pxPerPt},
              {'x': end.x * _pxPerPt, 'y': end.y * _pxPerPt},
            ],
          });
        case GraphicCubicTo(:final x1, :final y1, :final x2, :final y2, :final x3, :final y3):
          if (!inFigure) continue;
          final p1 = transform.transformPoint(GraphicPoint(x1 * sx, y1 * sy));
          final p2 = transform.transformPoint(GraphicPoint(x2 * sx, y2 * sy));
          curX = x3 * sx;
          curY = y3 * sy;
          final p3 = transform.transformPoint(GraphicPoint(curX, curY));
          ops.add({
            'op': 7,
            'points': [
              {'x': p1.x * _pxPerPt, 'y': p1.y * _pxPerPt},
              {'x': p2.x * _pxPerPt, 'y': p2.y * _pxPerPt},
              {'x': p3.x * _pxPerPt, 'y': p3.y * _pxPerPt},
            ],
          });
        case GraphicArcTo(:final widthRadius, :final heightRadius, :final startAngle, :final sweepAngle):
          if (!inFigure) continue;
          final rx = widthRadius * sx;
          final ry = heightRadius * sy;
          if (rx.abs() < 1e-7 || ry.abs() < 1e-7 || sweepAngle.abs() < 1e-7) continue;
          final startRad = startAngle * math.pi / 180.0;
          final sweepRad = sweepAngle * math.pi / 180.0;
          final cx = curX - rx * math.cos(startRad);
          final cy = curY - ry * math.sin(startRad);
          final segs = math.max(1, (sweepRad.abs() / (math.pi / 2.0)).ceil());
          final step = sweepRad / segs;
          final pts = <Map<String, Object?>>[];
          for (var s = 0; s < segs; s++) {
            final a0 = startRad + step * s;
            final a1 = a0 + step;
            final alpha = (4.0 / 3.0) * math.tan((a1 - a0) / 4.0);
            final x0 = cx + rx * math.cos(a0);
            final y0 = cy + ry * math.sin(a0);
            final x3 = cx + rx * math.cos(a1);
            final y3 = cy + ry * math.sin(a1);
            final c1 =
                transform.transformPoint(GraphicPoint(x0 - alpha * rx * math.sin(a0), y0 + alpha * ry * math.cos(a0)));
            final c2 =
                transform.transformPoint(GraphicPoint(x3 + alpha * rx * math.sin(a1), y3 - alpha * ry * math.cos(a1)));
            final end = transform.transformPoint(GraphicPoint(x3, y3));
            pts.add({'x': c1.x * _pxPerPt, 'y': c1.y * _pxPerPt});
            pts.add({'x': c2.x * _pxPerPt, 'y': c2.y * _pxPerPt});
            pts.add({'x': end.x * _pxPerPt, 'y': end.y * _pxPerPt});
            curX = x3;
            curY = y3;
          }
          ops.add({'op': 7, 'points': pts});
        case GraphicClose():
          if (inFigure) {
            ops.add({'op': 5, 'closed': true});
            inFigure = false;
          }
      }
    }
    if (inFigure) ops.add({'op': 5, 'closed': false});
    ops.add({'op': 3}); // EndPath
    ops.add({'op': 1}); // EndGeometry
    return ops;
  }

  List<Map<String, Object?>> _convertDrawingTextToGc2Elements(
    String baseId,
    DrawingTextFrame frame,
    AffineTransform2D paintTransform,
  ) {
    final orient = paintTransform.multiplied(frame.orientation);
    final rotDeg = math.atan2(orient.b, orient.a) * 180.0 / math.pi;
    final baseX = frame.bounds.left + frame.offset.x;
    final baseY = frame.bounds.top + frame.offset.y + frame.frame.verticalOffset;
    final elems = <Map<String, Object?>>[];
    var idx = 0;

    for (final line in frame.frame.lines) {
      final baselineYPt = baseY + line.y + line.baseline;
      for (final frag in line.fragments) {
        if (frag is! tl.InlineTextFragment) continue;
        final text = frag.displayText.substring(frag.displayStart, frag.displayStart + frag.displayLength);
        if (text.trim().isEmpty) continue;
        final pt = orient.transformPoint(GraphicPoint(baseX + line.x + frag.x, baselineYPt));
        final family = frag.requestedFamily.isEmpty ? defaultFontFamily : frag.requestedFamily;
        _fontFamilies.add(family);
        final colorArgb = frag.style?.foregroundArgb ?? 0xFF595959;
        final fontSizePx = frag.fontSize * _pxPerPt;
        final ascentPx = frag.ascent * _pxPerPt;
        elems.add({
          'id': '$baseId#t${idx++}',
          'text': {
            'location': {'x': pt.x * _pxPerPt, 'y': pt.y * _pxPerPt - ascentPx},
            'angle': rotDeg,
            'size': {'width': frag.width * _pxPerPt, 'height': (frag.ascent + frag.descent) * _pxPerPt},
            'text': text,
            'lines': [
              {
                'height': (frag.ascent + frag.descent) * _pxPerPt,
                'isTrimmed': false,
                'runs': [
                  {
                    'start': 0,
                    'length': text.length,
                    'baseline': ascentPx,
                    'format': {
                      'fill': {'color': _cssRgba(GraphicColor(colorArgb))},
                      'faceName': family,
                      'pixelSize': fontSizePx,
                      'weight': (frag.style?.weight ?? 400) >= 600 ? 700 : 400,
                      'style': frag.style?.italic == true ? 2 : 0,
                    },
                  },
                ],
              },
            ],
          },
        });
      }
    }
    return elems;
  }

  Map<String, Object?> _encodeTransform2D({
    required double widthPt,
    required double heightPt,
    required AffineTransform2D residualPt,
    GraphicTransform? authored,
  }) {
    final center = residualPt.transformPoint(GraphicPoint(widthPt / 2, heightPt / 2));
    final xPt = center.x - widthPt / 2;
    final yPt = center.y - heightPt / 2;
    final det = residualPt.a * residualPt.d - residualPt.b * residualPt.c;
    final flipX = det < 0;
    final rotRad = flipX ? math.atan2(residualPt.c, residualPt.d) : math.atan2(residualPt.b, residualPt.a);
    final rotDeg = rotRad * 180.0 / math.pi;

    return {
      'xPt': xPt,
      'yPt': yPt,
      'widthPt': widthPt,
      'heightPt': heightPt,
      'xEmu': (xPt * _emuPerPt).round(),
      'yEmu': (yPt * _emuPerPt).round(),
      'widthEmu': (widthPt * _emuPerPt).round(),
      'heightEmu': (heightPt * _emuPerPt).round(),
      'flipX': flipX,
      'flipY': authored != null && !flipX && authored.flipV && !authored.flipH ? true : false,
      'rotDeg': rotDeg,
      'rot60k': (rotDeg * 60000.0).round(),
      'matrixPt': [residualPt.a, residualPt.b, residualPt.c, residualPt.d, residualPt.tx, residualPt.ty],
    };
  }

  Map<String, Object?> _encodeGeometry(
    GraphicGeometry geom, {
    required double widthPt,
    required double heightPt,
    required double widthEmu,
    required double heightEmu,
  }) {
    final adjustments = geom.adjustmentValuesAt(widthEmu, heightEmu);
    Map<String, Object?>? customJson;
    if (geom.customDefinition case final custom?) {
      customJson = {
        'adjustments': [
          for (final a in custom.adjustments) {'name': a.name, 'formula': a.formula}
        ],
        'guides': [
          for (final g in custom.guides) {'name': g.name, 'formula': g.formula}
        ],
        'paths': [
          for (final p in custom.paths)
            {
              if (p.width != null) 'width': p.width,
              if (p.height != null) 'height': p.height,
              'fillMode': p.fillMode.name,
              'stroke': p.stroke,
              'commands': [for (final c in p.commands) _encodeCustomCmd(c)],
            },
        ],
        if (custom.textRectangle != null)
          'textRectangle': {
            'l': custom.textRectangle!.left,
            't': custom.textRectangle!.top,
            'r': custom.textRectangle!.right,
            'b': custom.textRectangle!.bottom,
          },
      };
    }

    List<Map<String, Object?>>? resolvedPathsJson;
    if (geom.isCustom) {
      final resolved = geom.resolveAt(width: widthPt > 0 ? widthPt : 1.0, height: heightPt > 0 ? heightPt : 1.0);
      resolvedPathsJson = [
        for (final p in resolved.customPaths)
          {
            'width': p.width,
            'height': p.height,
            'fillMode': p.fillMode.name,
            'stroke': p.stroke,
            'fillRule': p.fillRule == GraphicPathFillRule.evenOdd ? 'evenodd' : 'nonzero',
            'commands': [for (final c in p.commands) _encodeGraphicCmd(c)],
          },
      ];
    }

    return {
      if (geom.preset != null) 'preset': geom.preset,
      'isCustom': geom.isCustom,
      if (adjustments.isNotEmpty) 'adjustments': adjustments,
      if (customJson != null) 'customGeometry': customJson,
      if (resolvedPathsJson != null) 'resolvedPaths': resolvedPathsJson,
    };
  }

  Map<String, Object?> _encodeGraphicStyle(
    GraphicStyle style, {
    GraphicFill? overrideFill,
    bool hasOverrideFill = false,
    required GraphicSize sizePt,
  }) {
    final fill = hasOverrideFill ? overrideFill : (overrideFill ?? style.fill);
    return {
      if (fill != null) 'fill': _encodeGraphicFill(fill, sizePt),
      if (style.stroke != null) 'stroke': _encodeStroke(style.stroke!),
      if (style.shadow != null)
        'shadow': {
          'colorArgb': style.shadow!.color.argb & 0xFFFFFFFF,
          'blurRadiusPt': style.shadow!.blurRadius,
          'distancePt': style.shadow!.distance,
          'angleDeg': style.shadow!.angle,
        },
    };
  }

  Map<String, Object?>? _encodeGraphicFill(GraphicFill fill, GraphicSize sizePt) {
    switch (fill) {
      case GraphicSolidFill(:final color):
        if (color.alpha == 0) return null;
        return {'kind': 'solid', 'colorArgb': color.argb & 0xFFFFFFFF};
      case GraphicPatternFill(:final preset, :final foregroundColor, :final backgroundColor):
        return {
          'kind': 'pattern',
          'preset': preset,
          'foregroundArgb': foregroundColor.argb & 0xFFFFFFFF,
          'backgroundArgb': backgroundColor.argb & 0xFFFFFFFF,
        };
      case GraphicGradientFill(:final stops, :final kind, :final angle):
        if (stops.isEmpty) return null;
        return {
          'kind': kind == GraphicGradientKind.radial ? 'radial' : 'linear',
          'angleDeg': angle,
          'stops': [
            for (final s in stops) {'offset': s.position.clamp(0.0, 1.0), 'colorArgb': s.color.argb & 0xFFFFFFFF},
          ],
        };
      case GraphicPictureFill(:final resourceId, :final crop, :final opacity, :final placement):
        final resKey = _ensureGraphicResource(resourceId.value);
        return {
          'kind': 'picture',
          if (resKey != null) 'resourceKey': resKey,
          'opacity': opacity,
          'crop': {'left': crop.left, 'top': crop.top, 'right': crop.right, 'bottom': crop.bottom},
          'tile': placement.kind == GraphicPicturePlacementKind.tile
              ? {
                  'offsetXPt': placement.tileOffsetX,
                  'offsetYPt': placement.tileOffsetY,
                  'scaleX': placement.tileScaleX,
                  'scaleY': placement.tileScaleY,
                }
              : null,
        };
    }
  }

  Map<String, Object?>? _encodeSlideFill(SlideFill fill, GraphicSize slideSizePt) {
    switch (fill) {
      case SolidFill(:final color):
        return {'kind': 'solid', 'colorArgb': color.value & 0xFFFFFFFF};
      case GradientFill(:final stops, :final kind, :final angle):
        return {
          'kind': kind == SlideThemeGradientKind.radial ? 'radial' : 'linear',
          'angleDeg': angle,
          'stops': [
            for (final s in stops) {'offset': s.position.clamp(0.0, 1.0), 'colorArgb': s.color.value & 0xFFFFFFFF},
          ],
        };
      case PatternFill(:final preset, :final foregroundColor, :final backgroundColor):
        return {
          'kind': 'pattern',
          'preset': preset,
          'foregroundArgb': foregroundColor.value & 0xFFFFFFFF,
          'backgroundArgb': backgroundColor.value & 0xFFFFFFFF,
        };
      case ImageFill(:final imageId, :final crop, :final tile):
        final resKey = _ensureGraphicResource(imageId);
        return {
          'kind': 'picture',
          if (resKey != null) 'resourceKey': resKey,
          'crop': {'left': crop.left, 'top': crop.top, 'right': crop.right, 'bottom': crop.bottom},
          if (tile != null)
            'tile': {
              'offsetXPt': tile.offsetX,
              'offsetYPt': tile.offsetY,
              'scaleX': tile.scaleX,
              'scaleY': tile.scaleY
            },
        };
    }
  }

  Map<String, Object?> _encodeTextBoxStyle(GraphicTextBoxStyle s) => {
        'lInsEmu': (s.insetLeft * _emuPerPt).round(),
        'tInsEmu': (s.insetTop * _emuPerPt).round(),
        'rInsEmu': (s.insetRight * _emuPerPt).round(),
        'bInsEmu': (s.insetBottom * _emuPerPt).round(),
        'anchor': s.verticalAnchor.name,
        'centerAnchor': s.centerAnchor == true,
        'direction': s.direction.name,
        'autoFit': s.autoFit.name,
        'fontScale': s.fontScale,
        'lineSpacingReduction': s.lineSpacingReduction,
        'defaultLineSpacing': s.defaultLineSpacing.name,
        'wrapText': s.wrapText,
        'horizontalOverflow': s.horizontalOverflow.name,
        'verticalOverflow': s.verticalOverflow.name,
        'useParagraphSpacing': s.useParagraphSpacing,
        'rotationDeg': s.rotation,
        'upright': s.upright,
        if (s.columnCount != null) 'columnCount': s.columnCount,
        if (s.columnSpacingEmu != null) 'columnSpacingEmu': s.columnSpacingEmu,
        if (s.rightToLeftColumns != null) 'rtlColumns': s.rightToLeftColumns,
      };

  Map<String, Object?> _encodeTextBody(
    GraphicTextBody body,
    GraphicTextBoxStyle boxStyle, {
    required String slideNumberText,
    GraphicTextRunStyle? inheritedRunDefaults,
  }) {
    final parasJson = <Map<String, Object?>>[];
    for (final p in body.paragraphs) {
      final pStyle = p.style;
      final mergedDefaultRun = _mergeRunStyles(inheritedRunDefaults, pStyle.defaultRunStyle);
      final runsJson = <Map<String, Object?>>[];

      for (final inline in p.inlines) {
        switch (inline) {
          case GraphicTextRun():
            runsJson.add({
              'kind': 'run',
              'text': inline.text,
              'rPr': _encodeRunStyle(_mergeRunStyles(mergedDefaultRun, inline.style), fallbackPt: 18.0),
            });
          case GraphicTextField(:final cachedText, :final type, :final id, :final style):
            final text = type.toLowerCase().contains('slidenum') ? slideNumberText : cachedText;
            runsJson.add({
              'kind': 'field',
              'id': id ?? type,
              'fieldType': type,
              'text': text,
              'rPr': _encodeRunStyle(_mergeRunStyles(mergedDefaultRun, style), fallbackPt: 18.0),
            });
          case GraphicTextBreak(:final style):
            runsJson.add({
              'kind': 'break',
              'text': '\u000b',
              'rPr': _encodeRunStyle(_mergeRunStyles(mergedDefaultRun, style), fallbackPt: 18.0),
            });
          case GraphicTextTab(:final style):
            runsJson.add({
              'kind': 'tab',
              'text': '\t',
              'rPr': _encodeRunStyle(_mergeRunStyles(mergedDefaultRun, style), fallbackPt: 18.0),
            });
          case GraphicTextExtension():
            break;
        }
      }

      final endRunStyle = _mergeRunStyles(mergedDefaultRun, p.endParagraphStyle);
      final bulletJson = _encodeBullet(pStyle.listStyle);
      parasJson.add({
        'pPr': {
          'level': pStyle.level.clamp(0, 8),
          'alignment': (pStyle.alignment ?? GraphicTextAlignment.left).name,
          'marginLeftEmu': ((pStyle.marginLeft ?? 0.0) * _emuPerPt).round(),
          'marginRightEmu': ((pStyle.marginRight ?? 0.0) * _emuPerPt).round(),
          'indentEmu': ((pStyle.firstLineIndent ?? 0.0) * _emuPerPt).round(),
          'defaultTabSizeEmu': ((pStyle.defaultTabSize ?? 72.0) * _emuPerPt).round(),
          'rtl': pStyle.direction == GraphicParagraphDirection.rightToLeft,
          'eaLnBrk': pStyle.eastAsianLineBreak,
          'latinLnBrk': pStyle.latinLineBreak,
          'hangingPunct': pStyle.hangingPunctuation,
          'fontAlignment': pStyle.fontAlignment.name,
          if (pStyle.lineSpacing != null)
            'lineSpacing': _encodeTextSpacing(pStyle.lineSpacing!)
          else if (boxStyle.defaultLineSpacing == GraphicTextDefaultLineSpacing.powerPoint)
            'lineSpacing': {'kind': 'percent', 'value100k': 120000},
          if (pStyle.spaceBefore != null) 'spaceBefore': _encodeTextSpacing(pStyle.spaceBefore!),
          if (pStyle.spaceAfter != null) 'spaceAfter': _encodeTextSpacing(pStyle.spaceAfter!),
          if (pStyle.tabStops.isNotEmpty)
            'tabStops': [
              for (final t in pStyle.tabStops)
                {'posEmu': (t.position * _emuPerPt).round(), 'alignment': t.alignment.name},
            ],
          if (bulletJson != null) 'bullet': bulletJson,
          'defRPr': _encodeRunStyle(mergedDefaultRun, fallbackPt: 18.0),
        },
        'runs': runsJson,
        'endParaRPr': _encodeRunStyle(endRunStyle, fallbackPt: 18.0),
      });
    }
    return {'paragraphs': parasJson};
  }

  Map<String, Object?> _encodeRunStyle(GraphicTextRunStyle? style, {required double fallbackPt}) {
    final s = style ?? const GraphicTextRunStyle();
    final latin = (s.fontFamily != null && s.fontFamily!.isNotEmpty) ? s.fontFamily! : defaultFontFamily;
    final ea = (s.eastAsiaFontFamily != null && s.eastAsiaFontFamily!.isNotEmpty) ? s.eastAsiaFontFamily : null;
    _fontFamilies.add(latin);
    if (ea != null) _fontFamilies.add(ea);
    final sizePt = s.fontSize ?? fallbackPt;
    final colorArgb = s.color?.argb ?? 0xFF000000;
    return {
      'latinFont': latin,
      if (ea != null) 'eastAsiaFont': ea,
      'fontSizePt': sizePt,
      'szCentipts': (sizePt * 100.0).round().clamp(100, 400000),
      'bold': s.fontWeight == GraphicFontWeight.bold,
      'italic': s.fontStyle == GraphicFontStyle.italic,
      'underline': s.underline == true,
      'strikethrough': s.strikethrough == true,
      'baselinePct': (s.baseline * 100000.0).round(),
      'charSpacingCentipts': (s.characterSpacing * 100.0).round(),
      'cap': s.capitalization.name,
      if (s.language != null && s.language!.isNotEmpty) 'language': s.language,
      'rtl': s.rightToLeft,
      'colorArgb': colorArgb & 0xFFFFFFFF,
      if (s.highlightColor != null) 'highlightArgb': s.highlightColor!.argb & 0xFFFFFFFF,
    };
  }

  Map<String, Object?>? _encodeBullet(GraphicListStyle listStyle) {
    final marker = listStyle.marker;
    if (marker is GraphicNoListMarker) {
      return {'kind': 'none'};
    }
    final out = <String, Object?>{};
    switch (marker) {
      case GraphicNoListMarker():
        return {'kind': 'none'};
      case GraphicCharacterListMarker(:final text):
        out['kind'] = 'char';
        out['char'] = text.isEmpty ? '\u2022' : text;
      case GraphicAutoNumberListMarker(:final scheme, :final startAt):
        out['kind'] = 'autoNum';
        out['scheme'] = scheme;
        out['schemeId'] = _autoNumSchemeToId[scheme] ?? 8;
        out['startAt'] = math.max(1, startAt ?? 1);
      case GraphicPictureListMarker():
        out['kind'] = 'char';
        out['char'] = '\u2022';
    }
    switch (listStyle.color) {
      case GraphicBulletColorFollowText():
        out['colorFollowText'] = true;
      case GraphicBulletColorValue(:final color):
        if (color != null) out['colorArgb'] = color.argb & 0xFFFFFFFF;
    }
    switch (listStyle.size) {
      case GraphicBulletSizeFollowText():
        out['sizeFollowText'] = true;
      case GraphicBulletSizePercent(:final value):
        out['sizePct100k'] = (value * 100000.0).round().clamp(25000, 400000);
      case GraphicBulletSizePoints(:final points):
        out['sizeCentipts'] = (points * 100.0).round().clamp(100, 40000);
    }
    switch (listStyle.typeface) {
      case GraphicBulletTypefaceFollowText():
        out['fontFollowText'] = true;
      case GraphicBulletTypefaceValue(:final typeface):
        out['font'] = typeface;
        _fontFamilies.add(typeface);
    }
    return out;
  }

  String? _ensureGraphicResource(String rawId) {
    if (!embedImages || rawId.isEmpty) return null;
    if (_resources.containsKey(rawId)) return rawId;
    if (_attemptedResources.contains(rawId)) return null;
    _attemptedResources.add(rawId);

    final bytes = readResult.resourceBytes[GraphicResourceId(rawId)];
    if (bytes == null || bytes.isEmpty) return null;
    final mime = _sniffImageMime(bytes, rawId);
    if (mime == null) return null;
    _resources[rawId] = {
      'mimeType': mime,
      'byteLength': bytes.length,
      'dataUri': 'data:$mime;base64,${base64Encode(bytes)}',
    };
    return rawId;
  }
}

void _collectInheritedGroupFills(
  GraphicNode node,
  GraphicFill? currentGroupFill,
  Map<GraphicNodeId, GraphicFill> outByLeafId,
) {
  if (node is GraphicGroupNode) {
    final nextFill = node.fillSource == GraphicFillSource.group ? currentGroupFill : (node.fill ?? currentGroupFill);
    for (final child in node.children) {
      _collectInheritedGroupFills(child, nextFill, outByLeafId);
    }
  } else if (currentGroupFill != null) {
    outByLeafId[node.id] = currentGroupFill;
  }
}

({GraphicSize sizePt, AffineTransform2D residualPt}) _computeLeafSpace(
  SlideShape shape,
  GraphicNode? graphic,
  AffineTransform2D localToSlide,
) {
  final sourceW = shape.placement.frame.width;
  final sourceH = shape.placement.frame.height;
  final sx = localToSlide.scaleX;
  final sy = localToSlide.scaleY;
  final usableX = sx.isFinite && sx > 1e-6;
  final usableY = sy.isFinite && sy > 1e-6;
  final w = sourceW * (usableX ? sx : 1.0);
  final h = sourceH * (usableY ? sy : 1.0);
  final residual = localToSlide.multiplied(
    AffineTransform2D.scale(usableX ? 1.0 / sx : 1.0, usableY ? 1.0 / sy : 1.0),
  );
  final isConnector = graphic is GraphicConnectorNode;
  return (
    sizePt: GraphicSize(
      w.isFinite && (w > 0 || (isConnector && h > 0)) ? w : (isConnector ? 0.0 : 1.0),
      h.isFinite && (h > 0 || (isConnector && w > 0)) ? h : (isConnector ? 0.0 : 1.0),
    ),
    residualPt: residual,
  );
}

GraphicTextRunStyle _mergeRunStyles(GraphicTextRunStyle? base, GraphicTextRunStyle? top) {
  if (base == null) return top ?? const GraphicTextRunStyle();
  if (top == null) return base;
  return GraphicTextRunStyle(
    fontFamily: (top.fontFamily != null && top.fontFamily!.isNotEmpty) ? top.fontFamily : base.fontFamily,
    eastAsiaFontFamily: (top.eastAsiaFontFamily != null && top.eastAsiaFontFamily!.isNotEmpty)
        ? top.eastAsiaFontFamily
        : base.eastAsiaFontFamily,
    fontSize: top.fontSize ?? base.fontSize,
    fontWeight: top.fontWeight ?? base.fontWeight,
    fontStyle: top.fontStyle ?? base.fontStyle,
    color: top.color ?? base.color,
    underline: top.underline ?? base.underline,
    strikethrough: top.strikethrough ?? base.strikethrough,
    baseline: top.baseline != 0 ? top.baseline : base.baseline,
    scriptScale: top.scriptScale != 1 ? top.scriptScale : base.scriptScale,
    characterSpacing: top.characterSpacing != 0 ? top.characterSpacing : base.characterSpacing,
    capitalization: top.capitalization != GraphicTextCapitalization.none ? top.capitalization : base.capitalization,
    language: top.language ?? base.language,
    rightToLeft: top.rightToLeft || base.rightToLeft,
    highlightColor: top.highlightColor ?? base.highlightColor,
  );
}

Map<String, Object?> _encodeTextSpacing(GraphicTextSpacing spacing) => switch (spacing) {
      GraphicTextPercentSpacing(:final value) => {
          'kind': 'percent',
          'value100k': (value * 100000.0).round().clamp(0, 1000000),
        },
      GraphicTextPointSpacing(:final points) => {
          'kind': 'point',
          'centipts': (points * 100.0).round().clamp(0, 400000),
        },
    };

Map<String, Object?> _encodeStroke(GraphicStroke s) => {
      'colorArgb': s.color.argb & 0xFFFFFFFF,
      'widthPt': s.width,
      'widthEmu': (s.width * _emuPerPt).round(),
      'cap': s.cap.name,
      'join': s.join.name,
      if (s.dash != null) 'dash': s.dash,
      if (s.startArrow != null && s.startArrow != 'none')
        'startArrow': {'kind': s.startArrow, 'width': s.startArrowWidth.name, 'length': s.startArrowLength.name},
      if (s.endArrow != null && s.endArrow != 'none')
        'endArrow': {'kind': s.endArrow, 'width': s.endArrowWidth.name, 'length': s.endArrowLength.name},
    };

Map<String, Object?> _encodeCustomCmd(DrawingMlGeometryCommand cmd) => switch (cmd) {
      DrawingMlMoveTo(:final x, :final y) => {'kind': 'moveTo', 'x': x, 'y': y},
      DrawingMlLineTo(:final x, :final y) => {'kind': 'lineTo', 'x': x, 'y': y},
      DrawingMlArcTo(:final widthRadius, :final heightRadius, :final startAngle, :final sweepAngle) => {
          'kind': 'arcTo',
          'wR': widthRadius,
          'hR': heightRadius,
          'stAng': startAngle,
          'swAng': sweepAngle,
        },
      DrawingMlQuadraticTo(:final x1, :final y1, :final x2, :final y2) => {
          'kind': 'quadTo',
          'cx': x1,
          'cy': y1,
          'x': x2,
          'y': y2,
        },
      DrawingMlCubicTo(:final x1, :final y1, :final x2, :final y2, :final x3, :final y3) => {
          'kind': 'cubicTo',
          'c1x': x1,
          'c1y': y1,
          'c2x': x2,
          'c2y': y2,
          'x': x3,
          'y': y3,
        },
      DrawingMlClose() => {'kind': 'close'},
    };

Map<String, Object?> _encodeGraphicCmd(GraphicPathCommand cmd) => switch (cmd) {
      GraphicMoveTo(:final x, :final y) => {'kind': 'moveTo', 'x': x, 'y': y},
      GraphicLineTo(:final x, :final y) => {'kind': 'lineTo', 'x': x, 'y': y},
      GraphicArcTo(:final widthRadius, :final heightRadius, :final startAngle, :final sweepAngle) => {
          'kind': 'arcTo',
          'wR': widthRadius,
          'hR': heightRadius,
          'stAng': startAngle,
          'swAng': sweepAngle,
        },
      GraphicQuadraticTo(:final x1, :final y1, :final x2, :final y2) => {
          'kind': 'quadTo',
          'cx': x1,
          'cy': y1,
          'x': x2,
          'y': y2,
        },
      GraphicCubicTo(:final x1, :final y1, :final x2, :final y2, :final x3, :final y3) => {
          'kind': 'cubicTo',
          'c1x': x1,
          'c1y': y1,
          'c2x': x2,
          'c2y': y2,
          'x': x3,
          'y': y3,
        },
      GraphicClose() => {'kind': 'close'},
    };

GraphicTableBorders _resolveCellBorders(
  GraphicTableDocument document,
  GraphicTableCell cell,
  GraphicTableStyleResolver styleResolver,
) {
  final style = document.effectiveStyle;
  var resolved = const GraphicTableBorders();
  if (style != null) {
    final lastRow = document.rows.length - 1;
    final lastColumn = document.columns.length - 1;
    final regions = styleResolver.regionsForCoordinates(
      look: document.look,
      rightToLeft: document.rightToLeft,
      rowIndex: cell.rowIndex,
      columnIndex: cell.columnIndex,
      rowCount: document.rows.length,
      columnCount: document.columns.length,
      rowSpan: cell.rowSpan,
      columnSpan: cell.columnSpan,
    );
    final cellFirstCol =
        document.rightToLeft ? lastColumn - (cell.columnIndex + cell.columnSpan - 1) : cell.columnIndex;
    final cellLastCol = cellFirstCol + cell.columnSpan - 1;
    final cellLastRow = cell.rowIndex + cell.rowSpan - 1;

    for (final region in regions) {
      final rb = style.formatFor(region).borders;
      final (fr, lr, fc, lc) = switch (region) {
        GraphicTableStyleRegion.wholeTbl => (0, lastRow, 0, lastColumn),
        GraphicTableStyleRegion.band1H || GraphicTableStyleRegion.band2H => (cell.rowIndex, cellLastRow, 0, lastColumn),
        GraphicTableStyleRegion.band1V || GraphicTableStyleRegion.band2V => (0, lastRow, cellFirstCol, cellLastCol),
        GraphicTableStyleRegion.lastCol => (
            0,
            lastRow,
            document.rightToLeft ? 0 : lastColumn,
            document.rightToLeft ? 0 : lastColumn
          ),
        GraphicTableStyleRegion.firstCol => (
            0,
            lastRow,
            document.rightToLeft ? lastColumn : 0,
            document.rightToLeft ? lastColumn : 0
          ),
        GraphicTableStyleRegion.lastRow => (lastRow, lastRow, 0, lastColumn),
        GraphicTableStyleRegion.firstRow => (0, 0, 0, lastColumn),
        _ => (cell.rowIndex, cellLastRow, cellFirstCol, cellLastCol),
      };
      resolved = resolved.overlay(
        GraphicTableBorders(
          left: cellFirstCol <= fc ? rb.left : rb.insideVertical,
          right: cellLastCol >= lc ? rb.right : rb.insideVertical,
          top: cell.rowIndex <= fr ? rb.top : rb.insideHorizontal,
          bottom: cellLastRow >= lr ? rb.bottom : rb.insideHorizontal,
          diagonalDown: rb.diagonalDown,
          diagonalUp: rb.diagonalUp,
        ),
      );
    }
  }
  return resolved.overlay(cell.format.borders);
}

String _cssRgba(GraphicColor c) {
  final a = c.alpha / 255.0;
  if (a >= 0.998) {
    final hex = (c.argb & 0xFFFFFF).toRadixString(16).padLeft(6, '0');
    return '#$hex';
  }
  return 'rgba(${c.red},${c.green},${c.blue},${a.toStringAsFixed(3)})';
}

GraphicColor _shadeColor(GraphicColor c, double factor, {double opacityScale = 1.0}) {
  final a = (c.alpha * opacityScale).round().clamp(0, 255);
  if (factor == 1.0) return GraphicColor((a << 24) | (c.argb & 0xFFFFFF));
  final r = factor > 1.0
      ? (c.red + (255 - c.red) * (factor - 1.0)).round().clamp(0, 255)
      : (c.red * factor).round().clamp(0, 255);
  final g = factor > 1.0
      ? (c.green + (255 - c.green) * (factor - 1.0)).round().clamp(0, 255)
      : (c.green * factor).round().clamp(0, 255);
  final b = factor > 1.0
      ? (c.blue + (255 - c.blue) * (factor - 1.0)).round().clamp(0, 255)
      : (c.blue * factor).round().clamp(0, 255);
  return GraphicColor((a << 24) | (r << 16) | (g << 8) | b);
}

String? _sniffImageMime(Uint8List bytes, String rawId) {
  if (bytes.length >= 4 && bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47) {
    return 'image/png';
  }
  if (bytes.length >= 3 && bytes[0] == 0xFF && bytes[1] == 0xD8 && bytes[2] == 0xFF) {
    return 'image/jpeg';
  }
  if (bytes.length >= 3 && bytes[0] == 0x47 && bytes[1] == 0x49 && bytes[2] == 0x46) {
    return 'image/gif';
  }
  if (bytes.length >= 12 &&
      bytes[0] == 0x52 &&
      bytes[1] == 0x49 &&
      bytes[2] == 0x46 &&
      bytes[3] == 0x46 &&
      bytes[8] == 0x57 &&
      bytes[9] == 0x45 &&
      bytes[10] == 0x42 &&
      bytes[11] == 0x50) {
    return 'image/webp';
  }
  if (bytes.length >= 2 && bytes[0] == 0x42 && bytes[1] == 0x4D) {
    return 'image/bmp';
  }
  final lower = rawId.toLowerCase();
  if (lower.endsWith('.svg') ||
      utf8.decode(bytes.sublist(0, math.min(256, bytes.length)), allowMalformed: true).contains('<svg')) {
    return 'image/svg+xml';
  }
  return null;
}

Map<String, Object?> _runSdkBenchmarkInScope({
  required PresentationDocument document,
  required List<SlideDescriptor> descriptors,
  required tl.FontCollection fonts,
  required int registeredFaces,
  required int rounds,
}) {
  const resolver = SlidePageResolver();
  const compiler = SlideLayoutCompiler();
  final tableEngine = DrawingTableLayout(fonts);
  final chartEngine = ChartLayoutEngine(fonts);

  final durationsUs = <int>[];
  var shapeCount = 0;
  var textLineCount = 0;
  var tableCount = 0;
  var chartCount = 0;

  for (var round = 0; round < rounds; round++) {
    shapeCount = 0;
    textLineCount = 0;
    tableCount = 0;
    chartCount = 0;

    final sw = Stopwatch()..start();
    for (final desc in descriptors) {
      final page = resolver.resolve(document: document, slideId: desc.id, inputRevision: 0);
      final compiled = compiler.compile(page);
      final slideNo = document.catalog.firstSlideNumber + desc.index;
      final textEngine = DrawingTextLayout(fonts, fieldValues: {'slidenum': '$slideNo'});

      for (final shapeInput in compiled.shapes) {
        final stats = _layoutSdkShapeInput(shapeInput,
            textEngine: textEngine, tableEngine: tableEngine, chartEngine: chartEngine);
        shapeCount += stats.shapes;
        textLineCount += stats.textLines;
        tableCount += stats.tables;
        chartCount += stats.charts;
      }
    }
    sw.stop();
    durationsUs.add(sw.elapsedMicroseconds);
  }

  final sortedUs = List<int>.from(durationsUs)..sort();
  final medianUs = sortedUs[sortedUs.length ~/ 2];
  return {
    'engine': 'csofficesdk_presentation',
    'rounds': rounds,
    'registeredFaces': registeredFaces,
    'durationsUs': durationsUs,
    'medianLayoutUs': medianUs,
    'summary': {
      'slideCount': descriptors.length,
      'shapeCount': shapeCount,
      'textLineCount': textLineCount,
      'tableCount': tableCount,
      'chartCount': chartCount,
      'medianLayoutUs': medianUs,
    },
  };
}

({int shapes, int textLines, int tables, int charts}) _layoutSdkShapeInput(
  SlideShapeLayoutInput input, {
  required DrawingTextLayout textEngine,
  required DrawingTableLayout tableEngine,
  required ChartLayoutEngine chartEngine,
}) {
  switch (input) {
    case SlideGroupShapeLayoutInput(:final children):
      var s = 0;
      var l = 0;
      var t = 0;
      var c = 0;
      for (final child in children) {
        final st =
            _layoutSdkShapeInput(child, textEngine: textEngine, tableEngine: tableEngine, chartEngine: chartEngine);
        s += st.shapes;
        l += st.textLines;
        t += st.tables;
        c += st.charts;
      }
      return (shapes: s, textLines: l, tables: t, charts: c);

    case SlideTableShapeLayoutInput(:final tableDocument, :final size):
      final res = tableEngine.layout(tableDocument, displayedSize: size);
      var l = 0;
      for (final cmd in res.drawing.commands) {
        l += _countDrawingCmdLines(cmd);
      }
      return (shapes: 1, textLines: l, tables: 1, charts: 0);

    case SlideChartShapeLayoutInput(:final chartDocument, :final size):
      chartEngine.layout(chartDocument, viewport: size);
      return (shapes: 1, textLines: 0, tables: 0, charts: 1);

    case SlideLeafShapeLayoutInput(:final scene, :final compensateTextFlipH):
      final lines = _countSceneNodeTextLines(scene.root, textEngine, compensate: compensateTextFlipH);
      return (shapes: 1, textLines: lines, tables: 0, charts: 0);
  }
}

int _countSceneNodeTextLines(SceneNode node, DrawingTextLayout textEngine, {required bool compensate}) {
  var total = 0;
  switch (node) {
    case SceneGroupNode(:final children):
      for (final child in children) {
        total += _countSceneNodeTextLines(child, textEngine, compensate: compensate);
      }
    case SceneTextNode():
      final laid = textEngine.layoutSceneText(node, compensateHorizontalFlip: compensate);
      if (laid != null) total += laid.frame.lines.length;
    case ScenePathNode() ||
          ScenePictureNode() ||
          SceneChartReferenceNode() ||
          SceneHostedContentNode() ||
          ScenePlaceholderNode():
      break;
  }
  return total;
}

int _countDrawingCmdLines(DrawingCommand cmd) => switch (cmd) {
      DrawingText(:final layout) => layout.frame.lines.length,
      DrawingGroup(:final children) => children.fold<int>(0, (sum, c) => sum + _countDrawingCmdLines(c)),
      _ => 0,
    };
