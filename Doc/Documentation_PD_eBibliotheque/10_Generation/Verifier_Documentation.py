"""Vérifie les empreintes du dossier documentaire eBibliotheque."""
from pathlib import Path
import hashlib
import json
import sys
import xml.etree.ElementTree as ET

root = Path(__file__).resolve().parents[1]
manifest = json.loads((root / "10_Generation/Manifeste.json").read_text(encoding="utf-8"))
errors = []
for name, expected in manifest["sha256"].items():
    path = root / name
    if not path.is_file():
        errors.append(f"Fichier absent : {name}")
    elif hashlib.sha256(path.read_bytes()).hexdigest() != expected:
        errors.append(f"Empreinte différente : {name}")
for name, count in (("eBibliotheque_Architecture.oom", 10), ("eBibliotheque_Pipeline.oom", 20)):
    try:
        tree = ET.parse(root / "09_Modeles" / name)
        classes = [e for e in tree.iter() if e.tag.endswith("}Class") and "Id" in e.attrib]
        if len(classes) != count:
            errors.append(f"Nombre de classes inattendu : {name} ({len(classes)})")
    except (OSError, ET.ParseError) as exc:
        errors.append(f"{name} : {exc}")
if errors:
    print("\n".join(errors))
    sys.exit(1)
print(f"Contrôle réussi : {len(manifest['sha256'])} fichiers et 2 modèles.")
