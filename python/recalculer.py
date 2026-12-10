"""Recalcule un classeur avec LibreOffice (sans Excel) et renvoie le chemin de la copie calculée."""
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def recalculer(classeur: Path) -> Path:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) est introuvable")
    sortie = Path(tempfile.mkdtemp(prefix="recalc_"))
    subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(sortie), str(classeur)],
                   check=True, capture_output=True, timeout=300)
    return sortie / classeur.name


if __name__ == "__main__":
    print(recalculer(Path(sys.argv[1])))
