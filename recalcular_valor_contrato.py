"""Recalcula o "Valor total do contrato" dos processos licitatórios.

Regra (a mesma do cadastro/edição): soma do valor total das linhas da Atomed
na Planilha Resumo, calculada a partir dos itens da Planilha Processo
Licitatório. Só é aplicada em processos que têm Data adjudicação e itens com
quantidade e valor unitário vencedor.

Não mexe em:
  - processos sem Data adjudicação ou sem itens que gerem resumo;
  - processos em que a Atomed não aparece com nenhum item vencido (o cálculo
    daria R$ 0,00): esses só são LISTADOS para revisão, porque o valor atual
    pode ter sido digitado à mão ou os itens podem estar sem a empresa vencedora;
    para zerá-los mesmo assim, use --incluir-zeros;
  - o valor alterado manualmente (nem a justificativa dele);
  - nenhum outro campo.

Como usar (no console do PythonAnywhere, dentro da pasta do projeto):

    python3 recalcular_valor_contrato.py             # só MOSTRA o que mudaria
    python3 recalcular_valor_contrato.py --aplicar   # grava as correções
    python3 recalcular_valor_contrato.py --aplicar --incluir-zeros   # grava também os R$ 0,00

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


def diagnostico(lic):
    """Resumo dos itens de um processo, para entender por que deu R$ 0,00."""
    itens = list(lic.itens)
    com_valor = [i for i in itens if i.quantidade and i.valor_vencedor is not None
                 and i.empresa_vencedora != "fracassado"]
    sem_empresa = [i for i in com_valor if not i.empresa_vencedora]
    concorrentes = sorted({i.empresa_vencedora for i in com_valor
                           if i.empresa_vencedora and i.empresa_vencedora != EMPRESA_PROPRIA_LICITACAO})
    return (f"itens: {len(itens)} | com valor vencedor: {len(com_valor)} | "
            f"sem empresa vencedora: {len(sem_empresa)} | vencidos por: "
            f"{', '.join(concorrentes) if concorrentes else '(nenhum concorrente)'}")


def main():
    aplicar = "--aplicar" in sys.argv[1:]
    incluir_zeros = "--incluir-zeros" in sys.argv[1:]
    total_analisados = 0
    corrigir = []   # valor correto > 0
    revisar = []    # Atomed sem nenhum item vencido (valor correto = R$ 0,00)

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
                (revisar if novo == 0 else corrigir).append((lic, atual, novo))

        print(f"Processos analisados (com adjudicação e resumo): {total_analisados}")
        print(f"A corrigir (a Atomed tem itens vencidos): {len(corrigir)}")
        print(f"Para revisar (cálculo daria R$ 0,00): {len(revisar)}\n")

        if corrigir:
            print("=== A CORRIGIR ===")
            for lic, atual, novo in corrigir:
                print(f"  #{lic.id}  Edital {lic.edital}  |  {lic.orgao_licitante[:45]}")
                print(f"       atual: {brl(atual)}   ->   correto: {brl(novo)}")
        if revisar:
            print("\n=== PARA REVISAR (não serão alterados, salvo com --incluir-zeros) ===")
            for lic, atual, novo in revisar:
                print(f"  #{lic.id}  Edital {lic.edital}  |  {lic.orgao_licitante[:45]}")
                print(f"       atual: {brl(atual)}   ->   calculado: {brl(novo)}")
                print(f"       {diagnostico(lic)}")

        gravar = corrigir + (revisar if incluir_zeros else [])
        if not gravar:
            print("\nNada a gravar.")
            return

        if not aplicar:
            print(f"\nNada foi gravado. Com --aplicar seriam gravados {len(gravar)} processo(s).")
            return

        for lic, _atual, novo in gravar:
            lic.valor_total_contrato = novo
        db.session.commit()
        print(f"\nPronto: {len(gravar)} processo(s) corrigido(s).")
        if revisar and not incluir_zeros:
            print(f"{len(revisar)} processo(s) para revisão ficaram como estavam.")


if __name__ == "__main__":
    main()