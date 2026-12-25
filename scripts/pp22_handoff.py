#!/usr/bin/env python3
"""
Build a ProPresenter 22-importable .probundle from a foh-slides sermon deck.

    python scripts/pp22_handoff.py out/Deck.pptx --name "2026-12-27 - Title" [--out DIR] [--group Sermon]

Do not use this for a ProPresenter 7 protobuf workspace; run the propresenter skill's
`ruby workspace_probe.rb` first. This script is the PP 22 branch:

  0. Run the propresenter skill's workspace_probe.rb and refuse unless the active workspace
     is `pp22-native-loro-sqlite` (override with --skip-workspace-check for an offline build).
  1. Export the real deck from Microsoft PowerPoint to a temporary PDF (so Verdana,
     backgrounds and layout come from PowerPoint, not verify.py's previews).
  2. Rasterise every page to full-bleed 1920x1080 PNGs: Slide01.png, Slide02.png, ...
  3. Use pro-crud to build a ProPresenter 22 .probundle: one cue per slide, each a
     full-bleed slide element with its PNG as the element's media fill. The .pro payload is
     named after --name because ProPresenter names the imported presentation after that
     payload filename (not the bundle filename or the internal document name).
  4. Validate + render the bundle back and check every rendered slide matches its PNG
     (dimensions + mean pixel delta within static-renderer resampling tolerance), then
     print the file the operator opens in ProPresenter 22.

Requirements: macOS with Microsoft PowerPoint installed, pro-crud on PATH (or --pro-crud),
PyMuPDF, Pillow and python-pptx (the foh-slides scripts' requirements), and the propresenter
skill's pptools/workspace_probe.rb (or --skip-workspace-check).

PowerPoint may show a macOS "Grant File Access" dialog the first time this output folder
is used. Click Select..., choose the folder, then Grant Access; subsequent runs are quiet.
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SIZE = "1920x1080"
WIDTH, HEIGHT = 1920, 1080

POWERPOINT_SCRIPT = r'''
on run argv
  set pptxPath to item 1 of argv
  set pdfPath to item 2 of argv
  set expectedName to item 3 of argv
  tell application "Microsoft PowerPoint"
    open POSIX file pptxPath
    set d to active presentation
    if (name of d) is not expectedName then error "Unexpected active presentation: " & (name of d)
    save d in POSIX file pdfPath as save as PDF
    close d saving no
  end tell
end run
'''


class HandoffError(RuntimeError):
    pass


def run(cmd, timeout=None):
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except FileNotFoundError:
        raise HandoffError(f"not found: {cmd[0]}")
    except subprocess.TimeoutExpired:
        raise HandoffError(
            "PowerPoint export did not finish. If a 'Grant File Access' dialog is open, "
            "click Select..., choose the output folder, then Grant Access, and run again."
        )
    if r.returncode:
        detail = (r.stderr or r.stdout or "").strip()
        raise HandoffError(f"{' '.join(str(c) for c in cmd)} failed ({r.returncode}): {detail}")
    return r.stdout


def pro_crud_json(pro_crud, *args):
    out = run([pro_crud, *map(str, args)])
    try:
        return json.loads(out)
    except json.JSONDecodeError as e:
        raise HandoffError(f"pro-crud returned non-JSON for {' '.join(map(str, args))}: {e}\n{out[:400]}")


def export_pdf(pptx, pdf, timeout):
    with tempfile.NamedTemporaryFile("w", suffix=".applescript", delete=False) as f:
        f.write(POWERPOINT_SCRIPT)
        script = f.name
    try:
        run(["osascript", script, str(pptx), str(pdf), pptx.name], timeout=timeout)
    finally:
        os.unlink(script)
    if not pdf.is_file() or pdf.stat().st_size == 0:
        raise HandoffError(f"PowerPoint did not create a PDF at {pdf}")


def find_workspace_probe(explicit=None):
    if explicit:
        p = Path(explicit).expanduser().resolve()
        return p if p.is_file() else None
    here = Path(__file__).resolve()
    candidates = [
        here.parent.parent.parent / "propresenter" / "pptools" / "workspace_probe.rb",
        Path.home() / ".agents" / "skills" / "propresenter" / "pptools" / "workspace_probe.rb",
        Path.home() / ".config" / "opencode" / "skills" / "propresenter" / "pptools" / "workspace_probe.rb",
        Path.home() / ".claude" / "skills" / "propresenter" / "pptools" / "workspace_probe.rb",
        Path.home() / ".codex" / "skills" / "propresenter" / "pptools" / "workspace_probe.rb",
    ]
    for p in candidates:
        if p.is_file():
            return p
    return None


def check_workspace(probe_path, explicit):
    if probe_path is None:
        probe_path = find_workspace_probe(explicit)
    if probe_path is None:
        raise HandoffError(
            "cannot find the propresenter skill's workspace_probe.rb; pass --workspace-probe PATH "
            "or --skip-workspace-check to build an offline bundle for another machine"
        )
    try:
        r = subprocess.run(["ruby", str(probe_path), "--json"], capture_output=True, text=True, timeout=30)
    except FileNotFoundError:
        raise HandoffError("ruby not found; cannot run workspace_probe.rb")
    if r.returncode:
        raise HandoffError(f"workspace_probe.rb failed: {(r.stderr or r.stdout).strip()}")
    try:
        data = json.loads(r.stdout)
    except json.JSONDecodeError as e:
        raise HandoffError(f"workspace_probe.rb returned non-JSON: {e}")
    fmt = data.get("format")
    if fmt != "pp22-native-loro-sqlite":
        raise HandoffError(
            f"active ProPresenter workspace is '{fmt}', not ProPresenter 22. This script is the PP 22 "
            "handoff branch only (use the PP 7 path when the probe says pp7-protobuf, or pass "
            "--skip-workspace-check to build an offline bundle for another machine)."
        )
    active = data.get("active") or {}
    print(f"Active ProPresenter workspace: {active.get('root')} ({fmt})")


def render_pngs(pptx, pdf, outdir):
    import fitz  # PyMuPDF

    try:
        from pptx import Presentation
        deck_slides = len(Presentation(str(pptx)).slides)
    except Exception as e:
        raise HandoffError(f"cannot read {pptx} with python-pptx: {e}")

    doc = fitz.open(str(pdf))
    if doc.page_count != deck_slides:
        raise HandoffError(
            f"PDF has {doc.page_count} pages but the deck has {deck_slides} slides; "
            "PowerPoint export does not match the source deck"
        )
    width = max(2, len(str(doc.page_count)))
    expected = {f"Slide{i:0{width}d}.png" for i in range(1, doc.page_count + 1)}
    for old in sorted(outdir.glob("Slide*.png")):
        if old.name not in expected and old.stem[5:].isdigit():
            print(f"warning: leaving pre-existing {old.name} (not part of this {doc.page_count}-slide run)")
    pngs = []
    for i, page in enumerate(doc, 1):
        w, h = page.rect.width, page.rect.height
        if w <= 0 or h <= 0 or abs((w / h) - (WIDTH / HEIGHT)) > 0.002:
            raise HandoffError(
                f"slide {i} in the exported PDF is {w:.2f}x{h:.2f} pt, not a 16:9 canvas; "
                "cannot render full-bleed 1920x1080"
            )
        zoom = WIDTH / w
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        if (pix.width, pix.height) != (WIDTH, HEIGHT):
            raise HandoffError(
                f"slide {i} rendered {pix.width}x{pix.height}, expected {WIDTH}x{HEIGHT}"
            )
        path = outdir / f"Slide{i:0{width}d}.png"
        pix.save(str(path))
        pngs.append(path)
    doc.close()
    return pngs


def build_bundle(pro_crud, pngs, outdir, name, group_name):
    from PIL import Image, ImageChops

    work = outdir / "pp22_handoff_build.pro"
    safe_name = name.replace("/", "-").replace(":", "-")
    # ProPresenter names the imported presentation after the .pro payload inside the bundle
    # (not after the .probundle file or the document's internal name), so package the work
    # file under the requested name.
    payload = outdir / f"{safe_name}.pro"
    bundle = outdir / f"{safe_name}.probundle"
    for stale in (work, payload):
        if stale.exists():
            stale.unlink()

    def edit(*args):
        run([pro_crud, "edit", *map(str, args), "--output", str(work), "--replace"])

    def dump_doc():
        return pro_crud_json(pro_crud, "dump", work, "--format", "json")

    def last_slide():
        d = dump_doc()
        cue = d["presentation"]["cues"][-1]
        slide = next(a["slide"] for a in cue["actions"] if a["type"] == "presentationSlide")
        return d, slide

    run([pro_crud, "--version"])  # fail early with a clear message if missing
    run([pro_crud, "create", "presentation", "--output", str(work), "--name", name,
         "--size", SIZE, "--target-version", "22", "--replace"])
    d = dump_doc()
    group = d["presentation"]["groups"][0]["path"]
    edit("rename", work, "--path", group, "--name", group_name)

    for i, png in enumerate(pngs, 1):
        if i > 1:
            group = dump_doc()["presentation"]["groups"][0]["path"]
            edit("add-slide", work, "--group", group)
        _, slide = last_slide()
        base = slide["path"]
        edit("add-element", work, "--path", base, "--name", f"Slide {i} image",
             "--bounds", f"0,0,{WIDTH},{HEIGHT}", "--color", "#000000")
        _, slide = last_slide()
        element = slide["elements"][0]
        edit("set-media", work, "--path", element["path"] + "/fill/media", "--source", png)

    v = pro_crud_json(pro_crud, "validate", work, "--format", "json")
    if not v.get("valid"):
        raise HandoffError(f"pro-crud validate rejected {work}: {v.get('diagnostics')}")

    shutil.move(str(work), str(payload))
    run([pro_crud, "bundle", str(payload), "--output", str(bundle), "--target-version", "22",
         "--json", "--replace"])
    v = pro_crud_json(pro_crud, "validate", bundle, "--format", "json")
    if not v.get("valid"):
        raise HandoffError(f"pro-crud validate rejected {bundle}: {v.get('diagnostics')}")
    import zipfile
    with zipfile.ZipFile(bundle) as z:
        if f"{safe_name}.pro" not in z.namelist():
            raise HandoffError(
                f"{bundle.name} does not contain {safe_name}.pro; ProPresenter would import it "
                "under the wrong presentation name"
            )

    # Render the delivered bundle back and require every slide to be the expected full-bleed
    # image. pro-crud's static renderer resamples slightly (mean pixel delta ~1/255), so compare
    # mean absolute difference rather than demanding byte-exact pixels.
    with tempfile.TemporaryDirectory(prefix="pp22-verify-") as td:
        run([pro_crud, "render", str(bundle), "--format", "png", "--output", td, "--replace"])
        for i, png in enumerate(pngs, 1):
            rendered = Path(td) / f"{i}.png"
            if not rendered.is_file():
                raise HandoffError(f"pro-crud render did not produce slide {i} for {bundle}")
            a = Image.open(png).convert("RGB")
            b = Image.open(rendered).convert("RGB")
            if a.size != b.size:
                raise HandoffError(f"verify failed: rendered slide {i} is {b.size}, expected {a.size}")
            diff = ImageChops.difference(a, b)
            resample = getattr(Image, "Resampling", Image).BOX
            avg = diff.resize((1, 1), resample).getpixel((0, 0))
            mae = sum(avg) / len(avg)
            if mae > 2.5:
                raise HandoffError(
                    f"verify failed: rendered slide {i} differs from {png.name} (mean delta {mae:.2f}/255)"
                )
    for stale in (work, payload):
        if stale.exists():
            stale.unlink()
    return bundle


def main():
    ap = argparse.ArgumentParser(description="Build a ProPresenter 22 .probundle from a foh-slides sermon .pptx")
    ap.add_argument("pptx", type=Path, help="deck .pptx built by foh-slides")
    ap.add_argument("--name", required=True, help='ProPresenter presentation name, e.g. "2026-12-27 - Title"')
    ap.add_argument("--out", type=Path, help="output folder (default: <pptx folder>/<pptx stem>_pp22)")
    ap.add_argument("--group", default="Sermon", help="cue group name (default: Sermon)")
    ap.add_argument("--pro-crud", default=shutil.which("pro-crud"), help="path to pro-crud")
    ap.add_argument("--workspace-probe", type=Path,
                    help="path to propresenter/pptools/workspace_probe.rb (default: auto-discover)")
    ap.add_argument("--skip-workspace-check", action="store_true",
                    help="build an offline bundle without probing the active ProPresenter workspace")
    ap.add_argument("--powerpoint-timeout", type=int, default=300,
                    help="seconds to wait for PowerPoint export/Grant File Access (default: 300)")
    args = ap.parse_args()

    pptx = args.pptx.expanduser().resolve()
    if not pptx.is_file():
        raise HandoffError(f"no such deck: {pptx}")
    if not args.pro_crud:
        raise HandoffError("pro-crud not found on PATH; install it or pass --pro-crud (see propresenter skill references/propresenter-22.md)")
    if not args.skip_workspace_check:
        check_workspace(args.workspace_probe, args.workspace_probe)
    outdir = (args.out.expanduser().resolve() if args.out else pptx.parent / f"{pptx.stem}_pp22")
    outdir.mkdir(parents=True, exist_ok=True)

    print(f"Exporting PowerPoint slides: {pptx.name}")
    pdf = outdir / f".pp22_{os.getpid()}.pdf"
    try:
        export_pdf(pptx, pdf, args.powerpoint_timeout)
        pngs = render_pngs(pptx, pdf, outdir)
    finally:
        if pdf.exists():
            pdf.unlink()
    print(f"Rendered {len(pngs)} full-bleed {SIZE} PNGs -> {outdir}")
    print("Building ProPresenter 22 bundle with pro-crud...")
    bundle = build_bundle(args.pro_crud, pngs, outdir, args.name, args.group)
    print(f"Wrote: {bundle}")
    print(f"Presentation name in ProPresenter: {args.name}")
    print("Slides: " + ", ".join(p.name for p in pngs[:3]) + (" ..." if len(pngs) > 3 else ""))
    print("Import in ProPresenter 22: open the .probundle, pick the Library (Sermons for FOH")
    print("decks) and Playlist (No Playlist) in the Import Presentation dialog, then click OK.")
    print("Speaker notes do not transfer.")


if __name__ == "__main__":
    try:
        main()
    except HandoffError as e:
        sys.exit(f"pp22_handoff: {e}")
