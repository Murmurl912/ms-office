#!/usr/bin/env python3
"""
CSOfficeSDK (office_presentation) 与 PowerPoint Web (textlayout_opt.wasm + TS) 双引擎对比与验收脚本。

示例：
  python3 ms-office/ppt/compare_pptx.py \
    --inputs "testdata/office-samples/corpora/presentation/pptx/layouts/office/pptx/工作汇报 3.pptx" \
    --rounds 3 --verify-hit-test --test-edit --render-dir /tmp/pptweb_svg
"""

from __future__ import annotations

import argparse
import json
import os
import statistics
import subprocess
import sys
import tempfile
from pathlib import Path


def run_cmd(cmd: list[str], cwd: Path) -> str:
    proc = subprocess.run(cmd, cwd=str(cwd), capture_output=True, text=True)
    if proc.returncode != 0:
        raise RuntimeError(
            f"Command failed ({proc.returncode}): {' '.join(cmd)}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc.stdout.strip()


def run_one(
    repo_root: Path,
    file_path: Path,
    rounds: int,
    max_slides: int,
    fonts_dir: str | None,
    render_base_dir: Path | None,
    verify_hit_test: bool,
    test_edit: bool,
) -> dict:
    stem = file_path.stem.replace(" ", "_")
    with tempfile.TemporaryDirectory(prefix="pptweb_cmp_") as tmp:
        tmp_dir = Path(tmp)
        model_json = tmp_dir / f"{stem}_model.json"
        sdk_json = tmp_dir / f"{stem}_sdk.json"
        pptweb_json = tmp_dir / f"{stem}_pptweb.json"

        dart_cmd = [
            "dart",
            "run",
            "ms-office/ppt/export_pptx_model.dart",
            "--input",
            str(file_path),
            "--out",
            str(model_json),
            "--embed-images",
            "--render-charts",
            "--run-sdk",
            "--sdk-out",
            str(sdk_json),
            "--rounds",
            str(rounds),
        ]
        if max_slides > 0:
            dart_cmd.extend(["--max-slides", str(max_slides)])
        if fonts_dir:
            dart_cmd.extend(["--fonts-dir", fonts_dir])

        export_out = run_cmd(dart_cmd, repo_root)
        export_summary = json.loads(export_out.splitlines()[-1])

        node_cmd = [
            "node",
            "ms-office/ppt/ts/cli.ts",
            "--input",
            str(model_json),
            "--out",
            str(pptweb_json),
            "--rounds",
            str(rounds),
        ]
        if fonts_dir:
            node_cmd.extend(["--fonts-dir", fonts_dir])
        if verify_hit_test:
            node_cmd.append("--verify-hit-test")
        if test_edit:
            node_cmd.append("--test-edit")
        if render_base_dir is not None:
            slide_dir = render_base_dir / stem
            node_cmd.extend(["--render-dir", str(slide_dir)])

        node_out = run_cmd(node_cmd, repo_root)
        pptweb_summary = json.loads(node_out.splitlines()[-1])
        sdk_summary = json.loads(sdk_json.read_text(encoding="utf-8"))

        return {
            "file": str(file_path),
            "name": file_path.name,
            "sdkParseMs": round(export_summary["sdkParseUs"] / 1000.0, 2),
            "sdk": sdk_summary["summary"],
            "pptWeb": pptweb_summary["summary"],
            "hitTest": pptweb_summary.get("hitTest"),
            "incrementalEdit": pptweb_summary.get("incrementalEdit"),
            "renderDir": pptweb_summary.get("renderDir"),
        }


def collect_inputs(args_inputs: list[str], limit: int) -> list[Path]:
    found: list[Path] = []
    for raw in args_inputs:
        p = Path(raw)
        if p.is_file():
            found.append(p)
        elif p.is_dir():
            for ext in ("*.pptx", "*.ppt"):
                found.extend(sorted(p.rglob(ext)))
    if limit > 0:
        found = found[:limit]
    return found


def main() -> int:
    parser = argparse.ArgumentParser(description="Dual-engine PowerPoint benchmark (CSOfficeSDK vs PowerPoint Web)")
    parser.add_argument("--inputs", nargs="+", required=True, help="PPTX/PPT files or corpus directories")
    parser.add_argument("--limit", type=int, default=0, help="Max number of files to run (0=all)")
    parser.add_argument("--max-slides", type=int, default=0, help="Max slides per presentation (0=all)")
    parser.add_argument("--rounds", type=int, default=3, help="Benchmark rounds per file")
    parser.add_argument("--fonts-dir", default=None, help="Optional extra fonts directory")
    parser.add_argument("--render-dir", default=None, help="Output directory for per-slide SVGs")
    parser.add_argument("--out", default=None, help="Optional JSON report path")
    parser.add_argument("--verify-hit-test", action="store_true", help="Verify text/table hit-testing")
    parser.add_argument("--test-edit", action="store_true", help="Verify single-shape incremental edit equivalence")
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parents[2]
    files = collect_inputs(args.inputs, args.limit)
    if not files:
        print("No input files found.", file=sys.stderr)
        return 2

    render_dir = Path(args.render_dir) if args.render_dir else None
    results: list[dict] = []
    failures: list[dict] = []

    for f in files:
        try:
            res = run_one(
                repo_root=repo_root,
                file_path=f,
                rounds=args.rounds,
                max_slides=args.max_slides,
                fonts_dir=args.fonts_dir,
                render_base_dir=render_dir,
                verify_hit_test=args.verify_hit_test,
                test_edit=args.test_edit,
            )
            results.append(res)
            sdk_ms = res["sdk"]["medianLayoutUs"] / 1000.0
            web_ms = res["pptWeb"]["medianLayoutUs"] / 1000.0
            ht = res.get("hitTest")
            ht_str = f" hit={ht['passedTargets']}/{ht['checkedTargets']}" if ht else ""
            ie = res.get("incrementalEdit")
            ie_str = (
                f" inc={ie['incrementalEditUs']/1000.0:.2f}ms eq={ie['equivalencePass']}"
                if ie and ie.get("tested")
                else ""
            )
            print(
                f"[PASS] {f.name}: slides={res['sdk']['slideCount']} "
                f"sdk={sdk_ms:.1f}ms ({res['sdk']['textLineCount']}L) | "
                f"pptWeb={web_ms:.1f}ms ({res['pptWeb']['textShapes'] if 'textShapes' in res['pptWeb'] else res['pptWeb']['textShapeCount']}T/{res['pptWeb']['lineCount']}L){ht_str}{ie_str}",
                flush=True,
            )
        except Exception as exc:
            failures.append({"file": str(f), "error": str(exc)})
            print(f"[FAIL] {f.name}: {exc}", flush=True)

    report = {
        "total": len(files),
        "passed": len(results),
        "failed": len(failures),
        "medianSdkMs": round(statistics.median([r["sdk"]["medianLayoutUs"] / 1000.0 for r in results]), 2)
        if results
        else 0,
        "medianPptWebMs": round(statistics.median([r["pptWeb"]["medianLayoutUs"] / 1000.0 for r in results]), 2)
        if results
        else 0,
        "results": results,
        "failures": failures,
    }
    if args.out:
        out_p = Path(args.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({"total": report["total"], "passed": report["passed"], "failed": report["failed"], "medianSdkMs": report["medianSdkMs"], "medianPptWebMs": report["medianPptWebMs"]}))
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
