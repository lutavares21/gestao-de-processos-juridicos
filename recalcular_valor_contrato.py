"""Recalcula o "Valor total do contrato" dos processos licitatórios.

Regra (a mesma do cadastro/edição): soma do valor total das linhas da Atomed
na Planilha Resumo, calculada a partir dos itens da Planilha Processo
Licitatório. Só é aplicada em processos que têm Data adjudicação e itens com
quantidade e valor unitário vencedor.

Não mexe em:
  - processos sem Data adjudicação ou sem itens que gerem resumo;
  - o valor alterado manualmente (nem a justificativa dele);
  - nenhum outro campo.

Como usar (no console do PythonAnywhere, dentro da pasta do projeto):

    python3 recalcular_valor_contrato.py             # só MOSTRA o que mudaria
    python3 recalcular_valor_contrato.py --aplicar   # grava as correções

Rode primeiro sem --aplicar, confira a lista e, se estiver certa, rode com
--aplicar. Faça uma cópia do banco de dados antes (veja a mensagem no final).
"""
import sys
from decimal import Decimal

from app import app, db, Licitacao, montar_resumos_a_partir_dos_itens, EMPRESA_PROPRIA_LICITACAO


def brl(valor):
    if valor is None:
        return "(vazio)"
    texto = f"{Decimal(str(valor)):,.2f}"
    return "R$ " + texto.replace(",", "X").replace(".", ",").replace("X", ".")


def main():
    aplicar = "--aplicar" in sys.argv[1:]
    total_analisados = 0
    mudancas = []

    with app.app_context():
        for lic in Licitacao.query.order_by(Licitacao.id).all():
            if not lic.data_adjudicacao or not lic.itens:
                continue
            resumos = montar_resumos_a_partir_dos_itens(lic.itens)
            if not resumos:
                continue  # itens sem quantidade/valor: mantém o valor que já estava
            total_analisados += 1
            novo = sum(
                (r.valor_total for r in resumos if r.empresa_vencedora == EMPRESA_PROPRIA_LICITACAO),
                Decimal("0.00"),
            ).quantize(Decimal("0.01"))
            atual = None if lic.valor_total_contrato is None else Decimal(str(lic.valor_total_contrato)).quantize(Decimal("0.01"))
            if atual != novo:
                mudancas.append((lic, atual, novo))

        print(f"Processos analisados (com adjudicação e resumo): {total_analisados}")
        print(f"Processos com valor diferente do correto: {len(mudancas)}\n")
        for lic, atual, novo in mudancas:
            print(f"  #{lic.id}  Edital {lic.edital}  |  {lic.orgao_licitante[:45]}")
            print(f"       atual: {brl(atual)}   ->   correto: {brl(novo)}")

        if not mudancas:
            print("Nada a corrigir.")
            return

        if not aplicar:
            print("\nNada foi gravado. Se a lista estiver correta, rode de novo com --aplicar.")
            return

        for lic, _atual, novo in mudancas:
            lic.valor_total_contrato = novo
        db.session.commit()
        print(f"\nPronto: {len(mudancas)} processo(s) corrigido(s).")


if __name__ == "__main__":
    main()
