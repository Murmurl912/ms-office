/**
 * PowerPoint Web 离线排版与矢量渲染 CLI。
 *
 * 用法：
 *   node ms-office/ppt/ts/cli.ts --input <model.json> --out <result.json>
 *     [--rounds 3] [--fonts-dir <dir>] [--render-dir <svg_dir>] [--verify-hit-test] [--test-edit]
 */

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { prepareFontAssets } from './font-manager.ts';
import type { PptWebDocumentModel } from './model-schema.ts';
import {
  benchmarkIncrementalShapeEdit,
  composePresentation,
  verifyHitTestsAcrossPresentation,
} from './slide-composer.ts';
import { writeRenderedSlides } from './svg-renderer.ts';
import { PptTextWasmEngine } from './text-wasm-engine.ts';

interface CliArgs {
  input: string;
  out: string;
  rounds: number;
  fontsDir?: string;
  renderDir?: string;
  verifyHitTest: boolean;
  testEdit: boolean;
}

function parseArgs(argv: readonly string[]): CliArgs {
  let input = '';
  let out = '';
  let rounds = 3;
  let fontsDir: string | undefined;
  let renderDir: string | undefined;
  let verifyHitTest = false;
  let testEdit = false;

  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === '--verify-hit-test') {
      verifyHitTest = true;
      continue;
    }
    if (arg === '--test-edit') {
      testEdit = true;
      continue;
    }
    if (i + 1 >= argv.length) throw new Error(`Missing value for ${arg}`);
    const val = argv[++i];
    switch (arg) {
      case '--input':
        input = val;
        break;
      case '--out':
        out = val;
        break;
      case '--rounds':
        rounds = Math.max(1, Number(val) || 3);
        break;
      case '--fonts-dir':
        fontsDir = val;
        break;
      case '--render-dir':
        renderDir = val;
        break;
      default:
        throw new Error(`Unknown option: ${arg}`);
    }
  }
  if (!input || !out) {
    throw new Error('Required: --input <model.json> --out <result.json>');
  }
  return { input, out, rounds, fontsDir, renderDir, verifyHitTest, testEdit };
}

async function main(): Promise<void> {
  const args = parseArgs(process.argv.slice(2));
  const here = path.dirname(fileURLToPath(import.meta.url));
  const wasmDir = path.resolve(here, '../wasm');
  const model = JSON.parse(fs.readFileSync(args.input, 'utf8')) as PptWebDocumentModel;

  const fontConfig = prepareFontAssets({
    requestedFonts: model.meta.requestedFonts,
    embeddedFonts: model.embeddedFonts,
    fontsDir: args.fontsDir,
  });

  const wasm = await PptTextWasmEngine.create({ wasmDir, fontConfig });
  const composed = composePresentation(model, wasm, args.rounds);

  const hitTestSummary = args.verifyHitTest
    ? verifyHitTestsAcrossPresentation(composed, wasm)
    : undefined;
  const incrementalEditSummary = args.testEdit
    ? benchmarkIncrementalShapeEdit(composed, wasm)
    : undefined;
  const renderedFiles = args.renderDir ? writeRenderedSlides(composed, args.renderDir) : undefined;

  const report = {
    engine: 'ppt_web_wasm_ts',
    input: args.input,
    format: model.meta.format,
    loadedFontAssets: fontConfig.buffers.map((b) => b.label),
    summary: composed.metrics,
    ...(hitTestSummary ? { hitTest: hitTestSummary } : {}),
    ...(incrementalEditSummary ? { incrementalEdit: incrementalEditSummary } : {}),
    ...(renderedFiles ? { renderedSvgCount: renderedFiles.length, renderDir: args.renderDir } : {}),
  };

  fs.mkdirSync(path.dirname(path.resolve(args.out)), { recursive: true });
  fs.writeFileSync(args.out, JSON.stringify(report, null, 2), 'utf8');
  console.log(JSON.stringify(report));
}

main().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
