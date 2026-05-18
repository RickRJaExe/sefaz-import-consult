import subprocess
import re

resultado = subprocess.check_output(
    "certutil -user -store my",
    text=True,
    encoding="utf-8",
    errors="ignore"
)

blocos = resultado.split(
    "================ Certificado"
)

certificados = {}

for bloco in blocos:

    if "ICP-Brasil" not in bloco:
        continue

    try:

        requerente = re.search(
            r"Requerente:\s(.+)",
            bloco
        )

        thumb = re.search(
            r"Hash Cert\(sha1\):\s([a-fA-F0-9]+)",
            bloco
        )

        if not requerente or not thumb:
            continue

        requerente = requerente.group(1)

        thumb = thumb.group(1)

        cn = re.search(
            r"CN=([^:,]+)",
            requerente
        )

        if not cn:
            continue

        nome = cn.group(1).strip()

        # IGNORA GUIDS
        if len(nome) > 30 and "-" in nome:
            continue

        # IGNORA TRUST
        if nome.lower().startswith("trust_"):
            continue

        certificados[nome] = thumb

    except:
        pass

print("\nCERTIFICADOS ICP-BRASIL:\n")

for nome, thumb in certificados.items():

    print(f"{nome}")
    print(f"Thumbprint: {thumb}")
    print()