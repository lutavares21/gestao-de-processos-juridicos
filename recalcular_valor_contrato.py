"""Recalcula o "Valor total do contrato" dos processos licitatórios.

Regra (a mesma do cadastro/edição): soma do valor total das linhas da Atomed
na Planilha Resumo, calculada a partir dos itens da Planilha Processo
Licitatório. Só é aplicada em processos que têm Data adjudicação e itens com
quantidade e valor unitário vencedor.

Não mexe em:
  - processos sem Data adjudicação ou sem itens que gerem resumo;
  - o valor alterado manualmente (nem a justificativa dele);
  - nenhum outro campo.

Processos em que a Atomed não tem nenhum item vencido (cálculo = R$ 0,00):
  - se o valor atual é IGUAL à soma de todas as empresas (o valor que a regra
    antiga gravava) e todos os itens têm empresa vencedora, o valor é considerado
    um resíduo da regra antiga e pode ser zerado com --incluir-zeros;
  - nos demais casos (valor diferente da soma, itens sem empresa vencedora) o
    processo só é LISTADO para revisão manual e nunca é alterado pelo script.

Como usar (no console do PythonAnywhere, dentro da pasta do projeto):

    python3 recalcular_valor_contrato.py             # só MOSTRA o que mudaria
    python3 recalcular_valor_contrato.py --aplicar   # grava as correções
    python3 recalcular_valor_contrato.py --aplicar --incluir-zeros   # grava também os R$ 0,00 confirmados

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
    corrigir = []           # a Atomed tem itens vencidos
    zeros_confirmados = []  # R$ 0,00 e o valor atual = soma de todas as empresas (regra antiga)
    revisar = []            # R$ 0,00, mas o valor atual não é explicado pela regra antiga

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
            soma_todas = sum((r.valor_total for r in resumos), Decimal("0.00")).quantize(Decimal("0.01"))
            atual = None if lic.valor_total_contrato is None else Decimal(str(lic.valor_total_contrato)).quantize(Decimal("0.01"))
            if atual == novo:
                continue
            if novo > 0:
                corrigir.append((lic, atual, novo, soma_todas))
                continue
            itens_sem_empresa = [i for i in lic.itens if i.quantidade and i.valor_vencedor is not None
                                 and i.empresa_vencedora != "fracassado" and not i.empresa_vencedora]
            if atual == soma_todas and not itens_sem_empresa:
                zeros_confirmados.append((lic, atual, novo, soma_todas))
            else:
                revisar.append((lic, atual, novo, soma_todas))

        print(f"Processos analisados (com adjudicação e resumo): {total_analisados}")
        print(f"A corrigir (a Atomed tem itens vencidos): {len(corrigir)}")
        print(f"R$ 0,00 confirmados (valor atual = soma de todas as empresas): {len(zeros_confirmados)}")
        print(f"Para revisar manualmente: {len(revisar)}\n")

        def listar(titulo, lista, com_diagnostico=False):
            if not lista:
                return
            print(titulo)
            for lic, atual, novo, soma_todas in lista:
                print(f"  #{lic.id}  Edital {lic.edital}  |  {lic.orgao_licitante[:45]}")
                print(f"       atual: {brl(atual)}   ->   calculado: {brl(novo)}   (soma de todas as empresas: {brl(soma_todas)})")
                if com_diagnostico:
                    print(f"       {diagnostico(lic)}")
            print()

        listar("=== A CORRIGIR ===", corrigir)
        listar("=== R$ 0,00 CONFIRMADOS (só são gravados com --incluir-zeros) ===", zeros_confirmados, True)
        listar("=== PARA REVISAR MANUALMENTE (o script nunca altera estes) ===", revisar, True)

        gravar = corrigir + (zeros_confirmados if incluir_zeros else [])
        if not gravar:
            print("Nada a gravar.")
            return

        if not aplicar:
            print(f"Nada foi gravado. Com --aplicar seriam gravados {len(gravar)} processo(s).")
            return

        for lic, _atual, novo, _soma in gravar:
            lic.valor_total_contrato = novo
        db.session.commit()
        print(f"Pronto: {len(gravar)} processo(s) corrigido(s).")
        if revisar:
            print(f"{len(revisar)} processo(s) ficaram para revisão manual.")
        if zeros_confirmados and not incluir_zeros:
            print(f"{len(zeros_confirmados)} processo(s) com R$ 0,00 confirmado ficaram como estavam (use --incluir-zeros).")


if __name__ == "__main__":
    main()