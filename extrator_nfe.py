#!/usr/bin/env python3
"""
Extrator de itens de NF-e (modelo 55) a partir de arquivos .zip.

Uso:
    python extrator_nfe.py <pasta_ou_zip> [-o saida] [--formato csv|xlsx|ambos]

Gera uma linha por item (<det>) de cada NF-e, com:
    data de emissão, emitente (nome, CNPJ, IE, UF),
    destinatário (nome, CNPJ/CPF, IE, UF),
    produto (código, descrição, CFOP, NCM, CEST, quantidade, valor).
"""
import argparse
import csv
import io
import sys
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

COLUNAS = [
    "arquivo_zip", "arquivo_xml", "chave_acesso", "numero_nf", "data_emissao",
    "emit_nome", "emit_cnpj", "emit_ie", "emit_uf",
    "dest_nome", "dest_cnpj_cpf", "dest_ie", "dest_uf",
    "item", "cod_produto", "descricao_produto", "cfop", "ncm", "cest",
    "quantidade", "valor_total_item",
]


def _local(tag: str) -> str:
    """Remove o namespace da tag: '{ns}tag' -> 'tag'."""
    return tag.rsplit("}", 1)[-1]


def _filho(no, nome):
    """Primeiro filho direto com o nome local informado."""
    if no is None:
        return None
    for f in no:
        if _local(f.tag) == nome:
            return f
    return None


def _txt(no, *caminho) -> str:
    """Navega por filhos diretos e devolve o texto ('' se não existir)."""
    for nome in caminho:
        no = _filho(no, nome)
        if no is None:
            return ""
    return (no.text or "").strip()


def _decimal_br(valor: str) -> str:
    """Troca ponto por vírgula decimal (padrão Excel pt-BR)."""
    return valor.replace(".", ",") if valor else valor


def _parse_nfe(conteudo: bytes, zip_nome: str, xml_nome: str):
    """Devolve lista de linhas (dict) de uma NF-e; [] se não for NF-e mod. 55."""
    try:
        raiz = ET.fromstring(conteudo)
    except ET.ParseError:
        print(f"[aviso] XML inválido ignorado: {zip_nome}:{xml_nome}", file=sys.stderr)
        return []

    # Localiza <infNFe> (funciona para nfeProc/NFe/infNFe e NFe/infNFe)
    inf = next((e for e in raiz.iter() if _local(e.tag) == "infNFe"), None)
    if inf is None:
        return []  # evento, inutilização, CT-e etc.

    ide = _filho(inf, "ide")
    if _txt(ide, "mod") != "55":
        return []

    emit, dest = _filho(inf, "emit"), _filho(inf, "dest")
    # dhEmi (layout 3.10+) ou dEmi (layout 2.00)
    data = _txt(ide, "dhEmi") or _txt(ide, "dEmi")

    base = {
        "arquivo_zip": zip_nome,
        "arquivo_xml": xml_nome,
        "chave_acesso": (inf.get("Id") or "").replace("NFe", ""),
        "numero_nf": _txt(ide, "nNF"),
        "data_emissao": data[:10],
        "emit_nome": _txt(emit, "xNome"),
        "emit_cnpj": _txt(emit, "CNPJ") or _txt(emit, "CPF"),
        "emit_ie": _txt(emit, "IE"),
        "emit_uf": _txt(emit, "enderEmit", "UF"),
        "dest_nome": _txt(dest, "xNome"),
        "dest_cnpj_cpf": _txt(dest, "CNPJ") or _txt(dest, "CPF") or _txt(dest, "idEstrangeiro"),
        "dest_ie": _txt(dest, "IE"),
        "dest_uf": _txt(dest, "enderDest", "UF"),
    }

    linhas = []
    for det in inf:
        if _local(det.tag) != "det":
            continue
        prod = _filho(det, "prod")
        linha = dict(base)
        linha.update({
            "item": det.get("nItem", ""),
            "cod_produto": _txt(prod, "cProd"),
            "descricao_produto": _txt(prod, "xProd"),
            "cfop": _txt(prod, "CFOP"),
            "ncm": _txt(prod, "NCM"),
            "cest": _txt(prod, "CEST"),
            "quantidade": _decimal_br(_txt(prod, "qCom")),
            "valor_total_item": _decimal_br(_txt(prod, "vProd")),
        })
        linhas.append(linha)
    return linhas


def _ler_zip(fonte, zip_nome: str):
    """Percorre um zip (caminho ou bytes), inclusive zips aninhados."""
    try:
        with zipfile.ZipFile(fonte) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                nome = info.filename
                minusc = nome.lower()
                if minusc.endswith(".xml"):
                    yield from _parse_nfe(zf.read(info), zip_nome, nome)
                elif minusc.endswith(".zip"):
                    yield from _ler_zip(io.BytesIO(zf.read(info)), f"{zip_nome}>{nome}")
    except zipfile.BadZipFile:
        print(f"[aviso] ZIP inválido ignorado: {zip_nome}", file=sys.stderr)


def extrair(entrada: Path):
    zips = [entrada] if entrada.is_file() else sorted(entrada.rglob("*.zip"))
    if not zips:
        print("Nenhum .zip encontrado.", file=sys.stderr)
    for z in zips:
        yield from _ler_zip(z, z.name)


def salvar_csv(linhas, destino: Path):
    with open(destino, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=COLUNAS, delimiter=";")
        w.writeheader()
        w.writerows(linhas)


def salvar_xlsx(linhas, destino: Path):
    from openpyxl import Workbook  # import tardio: só se pedir xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "Itens NFe"
    ws.append(COLUNAS)
    texto = {"chave_acesso", "emit_cnpj", "emit_ie", "dest_cnpj_cpf", "dest_ie",
             "cod_produto", "cfop", "ncm", "cest"}  # preserva zeros à esquerda
    for l in linhas:
        row = []
        for c in COLUNAS:
            v = l[c]
            if c in ("quantidade", "valor_total_item") and v:
                v = float(v.replace(",", "."))
            row.append(v)
        ws.append(row)
    for idx, c in enumerate(COLUNAS, start=1):
        if c in texto:
            for cel in ws.iter_rows(min_row=2, min_col=idx, max_col=idx):
                cel[0].number_format = "@"
    ws.freeze_panes = "A2"
    wb.save(destino)


def main():
    ap = argparse.ArgumentParser(description="Extrai itens de NF-e 55 de arquivos .zip")
    ap.add_argument("entrada", type=Path, help="pasta com .zip (busca recursiva) ou um .zip")
    ap.add_argument("-o", "--saida", type=Path, default=Path("itens_nfe"),
                    help="nome base da saída, sem extensão (padrão: itens_nfe)")
    ap.add_argument("--formato", choices=["csv", "xlsx", "ambos"], default="csv")
    args = ap.parse_args()

    linhas = list(extrair(args.entrada))
    notas = len({l["chave_acesso"] for l in linhas})
    if args.formato in ("csv", "ambos"):
        salvar_csv(linhas, args.saida.with_suffix(".csv"))
    if args.formato in ("xlsx", "ambos"):
        salvar_xlsx(linhas, args.saida.with_suffix(".xlsx"))
    print(f"{notas} NF-e(s), {len(linhas)} item(ns) extraído(s).")


if __name__ == "__main__":
    main()
