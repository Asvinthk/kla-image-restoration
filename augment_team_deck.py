import html
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "output.pptx"
TARGET = ROOT / "team_image_restoration_report.pptx"
ADD_SLIDE = Path(r"C:\Users\asvin\.config\opencode\skills\pptx\scripts\add_slide.py")


def unpack(source: Path, destination: Path) -> None:
    with zipfile.ZipFile(source) as archive:
        archive.extractall(destination)


def add_slide(work: Path, source_slide: str, after: str) -> str:
    result = subprocess.run(
        [sys.executable, str(ADD_SLIDE), str(work), source_slide, "--after", after],
        check=True,
        capture_output=True,
        text=True,
    )
    match = re.search(r"Created ppt/slides/(slide\d+\.xml)", result.stdout)
    if not match:
        raise RuntimeError(f"Could not determine duplicated slide: {result.stdout}")
    return match.group(1)


def text_nodes(xml: str) -> list[tuple[str, str, str]]:
    pattern = re.compile(r"(<a:t(?:\s[^>]*)?>)(.*?)(</a:t>)", re.DOTALL)
    return [(m.group(1), m.group(2), m.group(3)) for m in pattern.finditer(xml)]


def replace_text_indices(path: Path, replacements: dict[int, str]) -> None:
    xml = path.read_text(encoding="utf-8")
    pattern = re.compile(r"(<a:t(?:\s[^>]*)?>)(.*?)(</a:t>)", re.DOTALL)
    index = 0

    def replace(match: re.Match[str]) -> str:
        nonlocal index
        current = index
        index += 1
        if current not in replacements:
            return match.group(0)
        return match.group(1) + html.escape(replacements[current], quote=False) + match.group(3)

    updated = pattern.sub(replace, xml)
    path.write_text(updated, encoding="utf-8")


def replace_first_exact(path: Path, old: str, new: str) -> None:
    xml = path.read_text(encoding="utf-8")
    old_xml = html.escape(old, quote=False)
    new_xml = html.escape(new, quote=False)
    if old_xml not in xml:
        raise RuntimeError(f"Text not found in {path.name}: {old}")
    path.write_text(xml.replace(old_xml, new_xml, 1), encoding="utf-8")


def edit_restormer_architecture(path: Path) -> None:
    replace_text_indices(
        path,
        {
            0: "09A",
            1: "RestormerSR Model",
            2: "RestormerSR Pipeline",
            6: "Backbone",
            7: "LR",
            9: "Transformer",
            10: "4-6-6-8",
            12: "HR head",
            13: "RRDB",
            15: "Upsample",
            16: "2x HR",
            20: "Backbone",
            21: "Core",
            22: "Refinement",
            23: "Output",
            24: "Restormer Block",
            25: "LayerNorm",
            27: "MDTA",
            29: "GDFN",
            31: "Residual",
            32: "MDTA -> GDFN -> residual",
            41: " [4-6-6-8]",
            43: " transformer blocks",
            45: " RRDB refinement",
            47: " bicubic + residual",
            49: " MDTA + GDFN",
            51: " 48",
            53: " [4-6-6-8]",
            56: " not reported",
        },
    )


def edit_restormer_config(path: Path) -> None:
    replace_text_indices(
        path,
        {
            0: "12A",
            1: "RestormerSR Config",
            5: "RestormerSR",
            6: " (restormer_sr)",
            8: " AdamW",
            10: " 3e-4",
            12: " Warmup/cosine",
            14: " 35",
            16: " 4 final",
            18: " competition",
            21: " 48",
            23: " [4-6-6-8]",
            25: " MDTA/GDFN",
            31: " not reported",
            33: "Charbonnier + FFT",
            34: ": 1.0 Charb + 0.02 FFT",
            35: "EMA + SWA + TTA",
        },
    )


def edit_restormer_comparison(path: Path) -> None:
    replace_text_indices(
        path,
        {
            0: "14A",
            1: "Team Model Summary",
            2: "PSNR / SSIM metrics",
            12: "SCUNetSR (TTA)",
            14: "27.28 dB",
            16: "0.7826",
            18: "0.3752",
            20: "0.0274",
            21: "RestormerSR",
            23: "27.8333 dB",
            25: "0.7647",
            27: "N/A",
            29: "N/A",
            30: "Best PSNR",
            31: "Model:",
            32: "RestormerSR",
            33: "Score:",
            34: "27.8333 dB",
            35: "Best SSIM",
            36: "Model:",
            37: "SCUNetSR",
            38: "Score:",
            39: "0.7826 (TTA)",
            40: "Common split recommended",
        },
    )


def edit_tracking(path: Path) -> None:
    replace_first_exact(path, "Architectures: NAFNet → SCUNetSR", "Architectures: NAFNet → SCUNetSR → RestormerSR")
    replace_first_exact(path, "2 architectures", "3 architectures")
    replace_first_exact(path, ": NAFNet, SCUNetSR", ": NAFNet, SCUNetSR, RestormerSR")


def rezip(work: Path, target: Path) -> None:
    if target.exists():
        target.unlink()
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
        for item in sorted(work.rglob("*")):
            if item.is_file():
                archive.write(item, item.relative_to(work).as_posix())


def main() -> None:
    if not SOURCE.exists():
        raise FileNotFoundError(SOURCE)
    with tempfile.TemporaryDirectory(prefix="team-deck-") as temp:
        work = Path(temp) / "unpacked"
        work.mkdir()
        unpack(SOURCE, work)

        architecture_slide = add_slide(work, "slide10.xml", "slide9.xml")
        config_slide = add_slide(work, "slide13.xml", "slide13.xml")
        comparison_slide = add_slide(work, "slide15.xml", "slide15.xml")

        edit_restormer_architecture(work / "ppt" / "slides" / architecture_slide)
        edit_restormer_config(work / "ppt" / "slides" / config_slide)
        edit_restormer_comparison(work / "ppt" / "slides" / comparison_slide)
        edit_tracking(work / "ppt" / "slides" / "slide14.xml")

        rezip(work, TARGET)

    print(TARGET)


if __name__ == "__main__":
    main()
