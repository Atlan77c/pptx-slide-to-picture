"""Wrapper Python du convertisseur PPTX -> image (aucune dependance externe).

Appelle le runtime Java embarque du package (dist/pptx2picture) via subprocess.

    from pptx2picture import slide_count, render_slides

    n = slide_count(r"C:\\docs\\cadrage.pptx")
    fichiers = render_slides(r"C:\\docs\\cadrage.pptx", "all", r"C:\\docs\\images")   # PNG
    un = render_slides(r"C:\\docs\\cadrage.pptx", 3, r"C:\\docs\\slide3.png")[0]

En ligne de commande : python pptx2picture.py fichier.pptx --slides all --out dossier
"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path
from typing import Iterable, Union

__all__ = ["Pptx2PictureError", "slide_count", "render_slides"]

SlideSpec = Union[int, str, Iterable[int]]


class Pptx2PictureError(RuntimeError):
    """Echec du convertisseur ; .returncode et .stderr sont disponibles."""

    def __init__(self, message: str, returncode: int | None = None, stderr: str = ""):
        super().__init__(message)
        self.returncode = returncode
        self.stderr = stderr


def _package_dir() -> Path:
    """Dossier du package : variable PPTX2PICTURE_HOME, sinon le dossier parent de ce script."""
    env = os.environ.get("PPTX2PICTURE_HOME")
    if env:
        return Path(env)
    return Path(__file__).resolve().parent.parent


def _command(pkg: Path) -> list[str]:
    java = pkg / "runtime" / "bin" / ("java.exe" if os.name == "nt" else "java")
    jar = pkg / "lib" / "pptx2picture.jar"
    for p in (java, jar):
        if not p.is_file():
            raise Pptx2PictureError(
                f"Package incomplet : {p} introuvable. "
                "Definir PPTX2PICTURE_HOME vers le dossier 'pptx2picture' du package."
            )
    opts = os.environ.get("PPTX2PICTURE_JAVA_OPTS", "-Xmx1g").split()
    return [str(java), *opts, "-Djava.awt.headless=true",
            f"-Dorg.slf4j.simpleLogger.defaultLogLevel={os.environ.get('PPTX2PICTURE_LOG', 'warn')}",
            "-jar", str(jar)]


def _run(args: list[str], timeout: float | None) -> subprocess.CompletedProcess:
    cmd = _command(_package_dir()) + args
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                              errors="replace", timeout=timeout, creationflags=flags)
    except subprocess.TimeoutExpired as e:
        raise Pptx2PictureError(f"Delai depasse ({timeout} s)") from e


def slide_count(pptx: Union[str, Path], timeout: float | None = 120) -> int:
    """Nombre de slides du fichier."""
    r = _run([str(pptx), "--count"], timeout)
    if r.returncode != 0:
        raise Pptx2PictureError(r.stderr.strip() or "Echec", r.returncode, r.stderr)
    return int(r.stdout.strip())


def _slides_arg(slides: SlideSpec) -> str:
    if isinstance(slides, int):
        return str(slides)
    if isinstance(slides, str):
        return slides
    return ",".join(str(int(s)) for s in slides)


def render_slides(
    pptx: Union[str, Path],
    slides: SlideSpec,
    out: Union[str, Path],
    *,
    fmt: str | None = None,
    scale: float | None = None,
    background: str | None = None,
    jpeg_quality: float | None = None,
    fix_text_overflow: bool = True,
    timeout: float | None = 600,
) -> list[Path]:
    """Convertit des slides (numerotees a partir de 1) et retourne les fichiers produits.

    slides : 3, "all", "1,4-6" ou [1, 4, 5].
    out    : fichier (une seule slide, avec extension .png/.jpg/.svg) ou dossier.
    fmt    : "png", "jpeg" ou "svg" (defaut : deduit de `out`, sinon png).
    Si certaines slides echouent, les autres sont produites puis Pptx2PictureError est levee
    (les fichiers deja produits restent sur disque).
    """
    args = [str(pptx), "--slides", _slides_arg(slides), "--out", str(out)]
    if fmt:
        args += ["--format", fmt]
    if scale is not None:
        args += ["--scale", str(scale)]
    if background:
        args += ["--background", background.lstrip("#")]
    if jpeg_quality is not None:
        args += ["--jpeg-quality", str(jpeg_quality)]
    if not fix_text_overflow:
        args.append("--no-fix-text-overflow")

    r = _run(args, timeout)
    produced = [Path(line) for line in r.stdout.splitlines() if line.strip()]
    if r.returncode != 0:
        msg = r.stderr.strip() or f"Echec (code {r.returncode})"
        err = Pptx2PictureError(msg, r.returncode, r.stderr)
        err.produced = produced  # type: ignore[attr-defined]
        raise err
    return produced


if __name__ == "__main__":
    # Passe-plat vers la CLI Java : python pptx2picture.py <args de la CLI>
    res = _run(sys.argv[1:], None)
    sys.stdout.write(res.stdout)
    sys.stderr.write(res.stderr)
    sys.exit(res.returncode)
