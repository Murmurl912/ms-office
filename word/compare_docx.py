#!/usr/bin/env python3
"""本地 DOCX 双引擎对照驱动：CSOfficeSDK (Dart AOT) vs Word Web (全量去混淆 TypeScript + 原生 Wasm 离线引擎)。"""

import argparse
import json
import os
import subprocess
from pathlib import Path


def parse_args():
    word_dir = Path(__file__).resolve().parent
    repo_root = word_dir.parents[1]
    default_assets = word_dir / "wasm"
    default_fonts = repo_root / "benchmark" / "assets" / "office_fonts_internal"

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inputs", nargs="+", type=Path, help="DOCX 文件或包含 DOCX 的目录")
    parser.add_argument(
        "--assets-dir",
        type=Path,
        default=Path(os.environ.get("WORD_WEB_ASSETS_DIR", str(default_assets))),
        help="Word Web 原生 Wasm 资产目录（默认读取 WORD_WEB_ASSETS_DIR）",
    )
    parser.add_argument(
        "--fonts-dir",
        type=Path,
        default=default_fonts if default_fonts.exists() else None,
        help="供双引擎共享的本地 TTF 字体目录",
    )
    parser.add_argument("--fallback-font", type=Path, help="可选兜底 TTF 字体路径")
    parser.add_argument(
        "--executor",
        choices=("auto", "wlad", "js", "both"),
        default="both",
        help="Word Web 页执行器模式：auto | wlad | js | both（默认 both 同时运行 WLAD 与 JS 执行器对照）",
    )
    parser.add_argument("--out-dir", type=Path, required=True, help="对照报告、中间模型与 SVG 渲染产物输出目录")
    parser.add_argument("--rounds", type=int, default=5, help="正式计时轮数（取中位数）")
    parser.add_argument("--warmup", type=int, default=2, help="Word Web V8/Wasm 预热轮数")
    parser.add_argument("--render-svg", action="store_true", help="将 Word Web 排版结果逐页渲染为高保真矢量 SVG")
    parser.add_argument("--verify-hit-test", action="store_true", help="运行双向点选命中与 CP 包围盒回归校验")
    parser.add_argument("--test-incremental", action="store_true", help="运行段落编辑增量重排缓存复用与冷排等价校验")
    parser.add_argument("--aot-exporter", type=Path, help="复用已编译的 export_docx_model AOT 可执行文件")
    return parser.parse_args()


def collect_docx_files(inputs):
    files = []
    for item in inputs:
        p = item.resolve()
        if p.is_file() and p.suffix.lower() in (".docx", ".doc"):
            files.append(p)
        elif p.is_dir():
            files.extend(sorted(p.rglob("*.docx")))
    if not files:
        raise SystemExit("未找到任何 .docx/.doc 输入文件")
    return files


def ensure_exporter_exe(repo_root: Path, out_dir: Path, prebuilt: Path | None) -> Path:
    if prebuilt and prebuilt.exists():
        return prebuilt.resolve()
    exe_path = out_dir / "bin" / "export_docx_model.exe"
    exe_path.parent.mkdir(parents=True, exist_ok=True)
    dart_src = Path(__file__).resolve().parent / "export_docx_model.dart"
    if not exe_path.exists() or exe_path.stat().st_mtime < dart_src.stat().st_mtime:
        subprocess.run(
            ["dart", "compile", "exe", str(dart_src), "-o", str(exe_path)],
            cwd=str(repo_root),
            check=True,
        )
    return exe_path


def find_native_text_library(repo_root: Path) -> str | None:
    candidates = list((repo_root / "packages" / "text_layout").rglob("libtext_layout*.dylib"))
    candidates += list((repo_root / "packages" / "text_layout").rglob("libtext_layout*.so"))
    return str(candidates[0]) if candidates else None


def main():
    args = parse_args()
    word_dir = Path(__file__).resolve().parent
    repo_root = word_dir.parents[1]
    out_dir = args.out_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    docx_files = collect_docx_files(args.inputs)
    exporter_exe = ensure_exporter_exe(repo_root, out_dir, args.aot_exporter)
    runner_ts = word_dir / "ts" / "cli.ts"

    env = os.environ.copy()
    if "TEXT_LAYOUT_LIBRARY" not in env:
        native_lib = find_native_text_library(repo_root)
        if native_lib:
            env["TEXT_LAYOUT_LIBRARY"] = native_lib

    records = []
    for idx, docx in enumerate(docx_files, start=1):
        slug = f"{idx:02d}_{docx.stem[:40]}"
        case_dir = out_dir / "cases" / slug
        case_dir.mkdir(parents=True, exist_ok=True)
        model_json = case_dir / "model.json"
        sdk_json = case_dir / "sdk.json"
        web_json = case_dir / "wordweb.json"
        svg_dir = case_dir / "svg" if args.render_svg else None

        export_cmd = [
            str(exporter_exe),
            "--input",
            str(docx),
            "--out",
            str(model_json),
            "--sdk-out",
            str(sdk_json),
            "--rounds",
            str(args.rounds),
        ]
        if args.render_svg:
            export_cmd.append("--embed-images")
        if args.fonts_dir:
            export_cmd.extend(["--fonts-dir", str(args.fonts_dir.resolve())])
        if args.fallback_font:
            export_cmd.extend(["--fallback-font", str(args.fallback_font.resolve())])

        subprocess.run(export_cmd, cwd=str(repo_root), env=env, check=True, stdout=subprocess.DEVNULL)

        web_cmd = [
            "node",
            "--disable-warning=ExperimentalWarning",
            str(runner_ts),
            "--model",
            str(model_json),
            "--executor",
            args.executor,
            "--assets-dir",
            str(args.assets_dir.resolve()),
            "--out",
            str(web_json),
            "--warmup",
            str(args.warmup),
            "--rounds",
            str(args.rounds),
        ]
        if args.fonts_dir:
            web_cmd.extend(["--fonts-dir", str(args.fonts_dir.resolve())])
        if args.fallback_font:
            web_cmd.extend(["--fallback-font", str(args.fallback_font.resolve())])
        if svg_dir:
            web_cmd.extend(["--svg-dir", str(svg_dir)])
        if args.verify_hit_test:
            web_cmd.append("--verify-hit-test")
        if args.test_incremental:
            web_cmd.append("--test-incremental")

        subprocess.run(web_cmd, cwd=str(repo_root), check=True, stdout=subprocess.DEVNULL)

        sdk_data = json.loads(sdk_json.read_text(encoding="utf-8"))["summary"]
        web_payload = json.loads(web_json.read_text(encoding="utf-8"))
        web_data = web_payload["summary"]

        rec = {
            "name": docx.name,
            "path": str(docx),
            "executor": web_payload.get("executor", args.executor),
            "sdkPages": sdk_data["pages"],
            "webPages": web_data["pages"],
            "sdkBodyLines": sdk_data["bodyLines"],
            "webBodyLines": web_data["bodyLines"],
            "webFootnoteLines": web_data.get("footnoteLines", 0),
            "sdkLayoutMs": round(sdk_data["medianLayoutUs"] / 1000.0, 2),
            "webPaginationMs": round(web_data["medianPaginationUs"] / 1000.0, 2),
            "webDisplayDrawMs": round(web_data["displayAndDrawUs"] / 1000.0, 2),
            "webTotalMs": round(web_data["totalColdWithDisplayUs"] / 1000.0, 2),
            "loadedFonts": web_data["loadedFonts"],
            "svgDir": str(svg_dir) if svg_dir else None,
        }
        if "comparison" in web_payload:
            comp = web_payload["comparison"]
            rec["wladPages"] = comp["wladPages"]
            rec["jsPages"] = comp["jsPages"]
            rec["wladBodyLines"] = comp["wladBodyLines"]
            rec["jsBodyLines"] = comp["jsBodyLines"]
            rec["wladPaginationMs"] = round(comp["wladPaginationUs"] / 1000.0, 2)
            rec["jsPaginationMs"] = round(comp["jsPaginationUs"] / 1000.0, 2)
        if "hitTestVerification" in web_data:
            rec["hitTestPass"] = web_data["hitTestVerification"]["pass"]
        if web_data.get("incrementalVerification"):
            inc = web_data["incrementalVerification"]
            rec["incrementalEquivalence"] = inc["exactEquivalence"]
            rec["incrementalMs"] = round(inc["incrementalReflowUs"] / 1000.0, 2)
            rec["reusedCachedPages"] = inc["reusedCachedPages"]
            rec["newlyFormattedPages"] = inc["newlyFormattedPages"]

        records.append(rec)
        if "wladPages" in rec:
            print(
                f"[{idx}/{len(docx_files)}] {docx.name}: "
                f"pages SDK={rec['sdkPages']} WLAD={rec['wladPages']} JS={rec['jsPages']} | "
                f"lines SDK={rec['sdkBodyLines']} WLAD={rec['wladBodyLines']} JS={rec['jsBodyLines']} (fn={rec['webFootnoteLines']}) | "
                f"SDK={rec['sdkLayoutMs']}ms WLAD={rec['wladPaginationMs']}ms JS={rec['jsPaginationMs']}ms",
                flush=True,
            )
        else:
            print(
                f"[{idx}/{len(docx_files)}] {docx.name}: "
                f"pages SDK={rec['sdkPages']} Web({rec['executor']})={rec['webPages']} | "
                f"lines SDK={rec['sdkBodyLines']} Web={rec['webBodyLines']} | "
                f"SDK={rec['sdkLayoutMs']}ms vs Web(page={rec['webPaginationMs']}ms, draw={rec['webDisplayDrawMs']}ms)",
                flush=True,
            )

    report_path = out_dir / "comparison_report.json"
    report_path.write_text(json.dumps({"cases": records}, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\n报告已写入: {report_path}")


if __name__ == "__main__":
    main()
