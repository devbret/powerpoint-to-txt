import logging
import shutil
import subprocess
from pathlib import Path


def libreoffice_available() -> bool:
    return shutil.which("libreoffice") is not None or shutil.which("soffice") is not None


def get_libreoffice_command() -> str:
    command = shutil.which("libreoffice") or shutil.which("soffice")

    if not command:
        raise RuntimeError(
            "LibreOffice was not found. Install LibreOffice to process legacy .ppt files."
        )

    return command


def convert_ppt_to_pptx(
    ppt_path: Path,
    conversion_dir: Path,
    logger: logging.Logger,
) -> Path:
    command = get_libreoffice_command()

    logger.info("Converting .ppt to .pptx: %s", ppt_path)

    profile_dir = conversion_dir / "lo_profile"

    result = subprocess.run(
        [
            command,
            "--headless",
            f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
            "--convert-to",
            "pptx",
            "--outdir",
            str(conversion_dir),
            str(ppt_path),
        ],
        capture_output=True,
        text=True,
        timeout=120,
    )

    if result.returncode != 0:
        raise RuntimeError(
            f"LibreOffice conversion failed for {ppt_path}\n"
            f"STDOUT: {result.stdout}\n"
            f"STDERR: {result.stderr}"
        )

    expected_path = conversion_dir / f"{ppt_path.stem}.pptx"

    if expected_path.exists():
        return expected_path

    converted_candidates = list(conversion_dir.glob("*.pptx"))

    if not converted_candidates:
        raise RuntimeError(f"No converted .pptx file found for {ppt_path}")

    return converted_candidates[0]
