"""Preenche MARCA e CÓDIGO DO PRODUTO dos processos já cadastrados, pelo MODELO.

Uso, na pasta do projeto:
    python preencher_marca_codigo.py            (só mostra o que seria feito)
    python preencher_marca_codigo.py --aplicar  (faz backup do banco e grava)

Só preenche campos vazios. A lista de produtos é lida do próprio
templates/cadastro_licitatorio.html.
"""
import re
import shutil
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

from app import app, db
from models import Licitacao

PASTA = Path(__file__).resolve().parent


def normalizar(texto):
    texto = unicodedata.normalize("NFD", texto or "")
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return " ".join(texto.upper().split())


def carregar_catalogo():
    html = (PASTA / "templates" / "cadastro_licitatorio.html").read_text(encoding="utf-8")
    achados = re.findall(r'^\s*"(.+?)": \["(.+?)", "(\d+)"\],?\s*$', html, re.M)
    if not achados:
        sys.exit("Lista de produtos não encontrada no cadastro_licitatorio.html.")
    por_nome, por_codigo = {}, {}
    for modelo, marca, codigo in achados:
        produto = (marca, codigo)
        por_nome[normalizar(modelo)] = produto
        # também vale o nome sem o código na frente
        por_nome[normalizar(re.sub(r"^\d{6}\s+", "", modelo))] = produto
        por_codigo[codigo] = produto
    return por_nome, por_codigo


def localizar(modelo, por_nome, por_codigo):
    nome = normalizar(modelo)
    if nome in por_nome:
        return por_nome[nome]
    # mais de um modelo no mesmo campo: fica para conferir à mão
    if " / " in nome or " + " in nome:
        return None
    # modelo digitado só com o código, ou começando por ele
    inicio = re.match(r"(\d{6})\b", nome)
    return por_codigo.get(inicio.group(1)) if inicio else None


def main():
    aplicar = "--aplicar" in sys.argv
    por_nome, por_codigo = carregar_catalogo()
    with app.app_context():
        if aplicar:
            banco = Path(db.engine.url.database)
            copia = banco.with_name(f"processos_backup_{datetime.now():%Y%m%d_%H%M%S}.db")
            shutil.copy2(banco, copia)
            print("Backup criado:", copia)

        preenchidos, sem_correspondencia = 0, {}
        pares = [(lic, item) for lic in Licitacao.query.order_by(Licitacao.id).all()
                 for item in lic.itens]
        for lic, item in pares:
            marca = (item.marca or "").strip()
            codigo = (item.codigo_produto or "").strip()
            if not (item.modelo or "").strip() or (marca and codigo):
                continue
            produto = localizar(item.modelo, por_nome, por_codigo)
            # não mistura: se o que já existe for de outro produto, deixa como está
            if not produto or (codigo and codigo != produto[1]) or (
                    marca and normalizar(marca) != normalizar(produto[0])):
                processo = f"Edital {lic.edital or '—'} | {lic.orgao_licitante or '—'}"
                sem_correspondencia.setdefault(processo, []).append(
                    f"item {item.item or item.ordem}: {item.modelo}")
                continue
            print(f"{item.modelo} -> marca {produto[0]}, código {produto[1]}")
            preenchidos += 1
            if aplicar:
                item.marca = marca or produto[0]
                item.codigo_produto = codigo or produto[1]

        if aplicar:
            db.session.commit()

    print(f"\n{preenchidos} item(ns) {'preenchido(s)' if aplicar else 'a preencher'}.")
    if sem_correspondencia:
        print("\nConferir à mão (modelo não reconhecido ou dados diferentes):")
        for processo, linhas in sem_correspondencia.items():
            print(f"\n{processo}")
            for linha in linhas:
                print(f"    {linha}")
    if not aplicar:
        print("\nNada foi gravado. Para gravar: python preencher_marca_codigo.py --aplicar")


if __name__ == "__main__":
    main()