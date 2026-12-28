# -*- coding: utf-8 -*-
"""
Modelo de dados do sistema de gestão de processos jurídicos.

Cada classe abaixo representa uma tabela do banco de dados.
"""

from datetime import date
from flask_sqlalchemy import SQLAlchemy
from flask_login import UserMixin

db = SQLAlchemy()

# Funções do sistema que podem ser liberadas, tipo de processo por tipo de
# processo, para o operador comum.
FUNCOES_PERMISSAO = ("cadastrar", "editar", "agenda", "panorama")


class Operador(db.Model, UserMixin):
    """Operador com acesso ao sistema. A senha nunca é guardada em texto
    puro - só o hash dela (gerado com werkzeug.security).

    nivel: 'administrador' (mais funções, o chefe) ou 'comum' (operador comum)."""
    __tablename__ = "operadores"

    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), nullable=False)
    login = db.Column(db.String(60), nullable=False, unique=True)
    email = db.Column(db.String(150))
    senha_hash = db.Column(db.String(255), nullable=False)
    nivel = db.Column(db.String(20), nullable=False, default="comum")

    # Permissões do operador comum, separadas por vírgula, no formato
    # "funcao:tipo" (ex.: "cadastrar:civel,editar:civel,agenda:trabalhista").
    # Funções: cadastrar, editar, agenda, panorama. Os tipos são os mesmos de
    # Processo.origem_cadastro. Valores antigos, só com o código do tipo
    # (ex.: "civel"), valem como todas as funções daquele tipo.
    # Administrador ignora este campo: tem acesso a tudo.
    areas_permitidas = db.Column(db.String(500), default="")

    @property
    def eh_administrador(self):
        return self.nivel == "administrador"

    @property
    def permissoes(self):
        """Conjunto de permissões 'funcao:tipo' do operador comum."""
        resultado = set()
        for item in (self.areas_permitidas or "").split(","):
            item = item.strip()
            if not item:
                continue
            if ":" in item:
                resultado.add(item)
            else:
                # Formato antigo: só o tipo -> todas as funções dele.
                for funcao in FUNCOES_PERMISSAO:
                    resultado.add(f"{funcao}:{item}")
        return resultado

    @property
    def areas(self):
        """Tipos de processo em que o operador tem alguma permissão."""
        return {p.split(":", 1)[1] for p in self.permissoes}

    def pode(self, funcao, tipo):
        """Administrador pode tudo. Operador comum precisa ter a função
        liberada para o tipo. Editar só vale se também puder cadastrar
        aquele tipo."""
        if self.eh_administrador:
            return True
        perms = self.permissoes
        if f"{funcao}:{tipo}" not in perms:
            return False
        if funcao == "editar":
            return f"cadastrar:{tipo}" in perms
        return True

    def tem_funcao(self, funcao):
        """Tem essa função liberada em pelo menos um tipo de processo?
        (usado nos itens de menu Agenda e Panorama)"""
        if self.eh_administrador:
            return True
        return any(p.startswith(funcao + ":") for p in self.permissoes)

    def pode_acessar(self, tipo):
        """Tem alguma função liberada para esse tipo de processo?"""
        return any(self.pode(funcao, tipo) for funcao in FUNCOES_PERMISSAO)


class RegistroAtividade(db.Model):
    """Log de atividades dos operadores no sistema (auditoria) - quem
    cadastrou, editou ou excluiu o quê, e quando. Visível só para
    administradores, na página /atividades.

    operador_nome é guardado separado do relacionamento porque precisa
    continuar aparecendo no histórico mesmo se aquele operador for
    excluído depois."""
    __tablename__ = "registros_atividade"

    id = db.Column(db.Integer, primary_key=True)
    operador_id = db.Column(db.Integer, db.ForeignKey("operadores.id"))
    operador_nome = db.Column(db.String(120), nullable=False)
    acao = db.Column(db.String(30), nullable=False)
    # 'processo_criado', 'processo_editado',
    # 'operador_criado', 'operador_editado', 'operador_excluido'
    descricao = db.Column(db.String(255), nullable=False)
    data_hora = db.Column(db.DateTime, default=db.func.now())

    operador = db.relationship("Operador", backref="atividades")


class Processo(db.Model):
    """Tabela principal - um registro por processo jurídico."""
    __tablename__ = "processos"

    id = db.Column(db.Integer, primary_key=True)

    # De qual página/formulário este processo foi cadastrado.
    # Usado para separar as listagens (Processos Cadastrados > Cível / Trabalhista).
    origem_cadastro = db.Column(db.String(30))  # 'civel', 'trabalhista'

    # --- Identificação ---
    numero_processo = db.Column(db.String(50), nullable=False, unique=True)
    juizado = db.Column(db.String(120))
    comarca = db.Column(db.String(120))
    uf = db.Column(db.String(2))
    tipo_acao = db.Column(db.String(50), nullable=False)
    # Valores possíveis para tipo_acao:
    # 'trabalhista', 'civel', 'juizado_especial_civel', 'tributario',
    # 'procon', 'acao_monitoria', 'acao_execucao'

    # --- Datas e audiências ---
    data_distribuicao = db.Column(db.Date, nullable=False)
    valor_causa = db.Column(db.Numeric(14, 2))
    # Valor da provisão (trabalhista): começa igual ao valor da causa, mas o
    # operador pode alterar. É o que o Panorama usa como "exposição em aberto";
    # quando vazio (processos antigos e cíveis), vale o valor da causa.
    valor_provisao = db.Column(db.Numeric(14, 2))
    # Os nomes das colunas no banco continuam os antigos (data_audiencia_1 etc.),
    # então NÃO precisa migrar o banco: só o nome usado no código mudou.
    proxima_audiencia = db.Column("data_audiencia_1", db.Date)
    proxima_audiencia_horario = db.Column("audiencia_1_horario", db.String(5))   # 'HH:MM'
    proxima_audiencia_tipo = db.Column("audiencia_1_tipo", db.String(20))
    # modalidade: 'presencial', 'telepresencial', 'videoconferencia', 'hibrida'
    proxima_audiencia_link = db.Column("audiencia_1_link", db.String(255))
    ultima_audiencia = db.Column("data_audiencia_2", db.Date)
    audiencia_inicial = db.Column("data_audiencia_3", db.Date)
    data_arquivamento = db.Column(db.Date)

    # --- Organização interna ---
    centro_resultado = db.Column(db.String(120))  # CR
    escritorio = db.Column(db.String(120))

    # --- Resultado e status ---
    resultado = db.Column(db.String(30))
    # 'ganhamos', 'perdemos', 'acordo'
    sentenca = db.Column(db.String(20))
    # 'procedente', 'procedente_parcial', 'improcedente'
    status = db.Column(db.String(20), default="ativo")
    # 'ativo', 'ativo_sem_exposicao', 'arquivado', 'suspenso'
    risco = db.Column(db.String(20))
    # 'possivel', 'provavel', 'remoto'
    grau_instancia = db.Column(db.String(30))
    # Cível e Cível - Recuperação de Crédito:
    #   'primeira_instancia', 'segunda_instancia_tj', 'segunda_instancia_trf',
    #   'execucao', 'stj', 'stf', 'nao_informado'
    # Trabalhista:
    #   'primeira_instancia', 'segunda_instancia_trt', 'execucao',
    #   'tst', 'stf', 'nao_informado'

    # --- Acompanhamento ---
    resumo = db.Column(db.Text)
    arquivo_relatorio = db.Column(db.String(255))  # caminho do arquivo importado

    # --- Valores financeiros ---
    valor_final = db.Column(db.Numeric(14, 2))
    honorarios_advogado = db.Column(db.Numeric(14, 2))
    economia_gerada = db.Column(db.Numeric(14, 2))
    honorarios_periciais = db.Column(db.Numeric(14, 2))
    custas_processuais = db.Column(db.Numeric(14, 2))
    deposito_recursal = db.Column(db.Numeric(14, 2))
    valor_alvara = db.Column(db.Numeric(14, 2))
    data_alvara = db.Column(db.Date)

    # --- Controle interno ---
    data_cadastro = db.Column(db.DateTime, default=db.func.now())

    # --- Relacionamentos (dados que se repetem) ---
    partes = db.relationship(
        "Parte", backref="processo", cascade="all, delete-orphan"
    )
    advogados = db.relationship(
        "Advogado", backref="processo", cascade="all, delete-orphan"
    )
    movimentos = db.relationship(
        "Movimento", backref="processo", cascade="all, delete-orphan"
    )
    pedidos_trabalhistas = db.relationship(
        "PedidoTrabalhista", backref="processo", cascade="all, delete-orphan"
    )
    rateio_crs = db.relationship(
        "RateioCR", backref="processo", cascade="all, delete-orphan"
    )
    pedidos_civeis = db.relationship(
        "PedidoCivel", backref="processo", cascade="all, delete-orphan"
    )
    titulos_recuperacao = db.relationship(
        "TituloRecuperacao", backref="processo", cascade="all, delete-orphan"
    )
    acordos_recebimento = db.relationship(
        "AcordoRecebimento", backref="processo", cascade="all, delete-orphan"
    )

    # --- Nomes antigos (compatibilidade, somente leitura) ---
    # Templates que ainda usam p.data_audiencia_1 etc. continuam funcionando
    # até serem atualizados. Depois de trocar todos, este bloco pode ser apagado.
    @property
    def data_audiencia_1(self):
        return self.proxima_audiencia

    @property
    def audiencia_1_horario(self):
        return self.proxima_audiencia_horario

    @property
    def audiencia_1_tipo(self):
        return self.proxima_audiencia_tipo

    @property
    def audiencia_1_link(self):
        return self.proxima_audiencia_link

    @property
    def data_audiencia_2(self):
        return self.ultima_audiencia

    @property
    def data_audiencia_3(self):
        return self.audiencia_inicial

    @property
    def dias_ativos(self):
        """Calcula os dias ativos a partir da data de distribuição.
        Não é salvo no banco - é calculado sempre que consultado."""
        if not self.data_distribuicao:
            return None
        fim = self.data_arquivamento or date.today()
        return (fim - self.data_distribuicao).days

    @property
    def cor_pedidos(self):
        """Cor de destaque do número do processo, com base na situação dos
        pedidos/verbas trabalhistas (pior caso primeiro):
        'vermelho' se algum pedido está deferido (reclamação julgada
        procedente contra a empresa), 'amarelo' se algum ainda está em
        análise, 'verde' se todos estão indeferidos (empresa venceu).
        None se não há pedidos cadastrados."""
        if not self.pedidos_trabalhistas:
            return None
        situacoes = {pedido.status for pedido in self.pedidos_trabalhistas}
        if "deferido" in situacoes:
            return "vermelho"
        if "em_analise" in situacoes:
            return "amarelo"
        return "verde"

    @property
    def cor_titulos(self):
        """Mesma lógica de cor_pedidos, mas para os títulos de Recuperação
        de Crédito. Aqui a leitura é invertida em relação ao trabalhista:
        aqui a empresa é quem cobra, então 'deferido' é bom (verde) e
        'indeferido' é ruim (vermelho)."""
        if not self.titulos_recuperacao:
            return None
        situacoes = {titulo.status for titulo in self.titulos_recuperacao}
        if "indeferido" in situacoes:
            return "vermelho"
        if "em_analise" in situacoes:
            return "amarelo"
        return "verde"

    @property
    def total_titulos_recuperacao(self):
        """Soma a coluna Total de todos os títulos em recuperação."""
        if not self.titulos_recuperacao:
            return None
        return sum((titulo.total or 0) for titulo in self.titulos_recuperacao)

    @property
    def total_acordo(self):
        """Valor do acordo: soma o Valor da Parcela de todas as parcelas.
        None se não há parcela com valor cadastrado."""
        valores = [
            parcela.valor_parcela for parcela in self.acordos_recebimento
            if parcela.valor_parcela is not None
        ]
        if not valores:
            return None
        return sum(valores)

    @property
    def sentenca_a_receber(self):
        """Sentença à receber = valor do acordo - parcelas já pagas.

        Uma parcela conta como paga pelo Valor Recebido dela; se esse campo
        estiver vazio e a Situação estiver como "Recebido", conta pelo Valor
        da Parcela. Parcela "Pendente" ou "Recebido parcial" sem Valor
        Recebido não abate nada. None se não há valor de acordo."""
        total = self.total_acordo
        if total is None:
            return None
        pago = 0
        for parcela in self.acordos_recebimento:
            if parcela.valor_recebido:
                pago += parcela.valor_recebido
            elif parcela.situacao == "pago" and parcela.valor_parcela:
                pago += parcela.valor_parcela
        return total - pago

    @property
    def total_recebido_acordo(self):
        """Soma a coluna Valor Recebido de todas as parcelas do acordo."""
        if not self.acordos_recebimento:
            return None
        return sum((parcela.valor_recebido or 0) for parcela in self.acordos_recebimento)


class Parte(db.Model):
    """Nome da parte envolvida no processo. Um processo pode ter várias de cada lado.
    Os valores de 'tipo' dependem da origem do cadastro:
    - processos cíveis (origem_cadastro='civel'): 'autor' / 'reu'
    - processos trabalhistas (origem_cadastro='trabalhista'): 'reclamante' / 'reclamada'
    """
    __tablename__ = "partes"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    tipo = db.Column(db.String(20), nullable=False)
    nome = db.Column(db.String(200), nullable=False)


class Advogado(db.Model):
    """Advogado que representa um dos lados do processo (autor ou réu).
    Até 5 por lado. Fica ligado ao processo, não a um nome de parte
    específico, porque na prática o(s) advogado(s) representa(m) o
    lado inteiro."""
    __tablename__ = "advogados"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    lado = db.Column(db.String(10), nullable=False)  # 'autor' ou 'reu'
    nome = db.Column(db.String(200), nullable=False)
    oab = db.Column(db.String(30))


class Movimento(db.Model):
    """Histórico de movimentações do processo (lista que vai crescendo)."""
    __tablename__ = "movimentos"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    data_movimento = db.Column(db.Date, nullable=False)
    tipo_movimento = db.Column(db.String(200), nullable=False)


class PedidoTrabalhista(db.Model):
    """Pedidos/verbas de processos trabalhistas, com seus valores."""
    __tablename__ = "pedidos_trabalhistas"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    verba = db.Column(db.String(200), nullable=False)
    valor = db.Column(db.Numeric(14, 2))

    status = db.Column(db.String(20), default="em_analise")
    # 'em_analise', 'deferido', 'indeferido'

class RateioCR(db.Model):
    """Quando o Centro de Resultados é 'rateio', lista os CRs que
    entram nesse rateio (um processo pode ratear entre vários CRs)."""
    __tablename__ = "rateio_crs"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    centro_resultado = db.Column(db.String(120), nullable=False)


class TituloRecuperacao(db.Model):
    """Títulos (notas fiscais) cobrados em um processo de Recuperação de
    Crédito. Cada linha vem de uma planilha importada na tela de cadastro
    ou é digitada manualmente, e pode ser corrigida em tela antes de salvar.

    As colunas espelham a planilha usada pelo escritório:
    Company, Cliente, Nota Fiscal, Emissão, Vencimento, Valor, Saldo,
    Juros, Correção, Outros, Total."""
    __tablename__ = "titulos_recuperacao"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    company = db.Column(db.String(120))
    cliente = db.Column(db.String(200))
    nota_fiscal = db.Column(db.String(60))
    emissao = db.Column(db.Date)
    vencimento = db.Column(db.Date)

    valor = db.Column(db.Numeric(14, 2))
    saldo = db.Column(db.Numeric(14, 2))
    juros = db.Column(db.Numeric(14, 2))
    correcao = db.Column(db.Numeric(14, 2))
    outros = db.Column(db.Numeric(14, 2))
    total = db.Column(db.Numeric(14, 2))

    status = db.Column(db.String(20), default="em_analise")
    # 'em_analise', 'deferido', 'indeferido'

    # Ordem em que a linha aparece na tabela (mantém a ordem da planilha).
    ordem = db.Column(db.Integer, default=0)


class AcordoRecebimento(db.Model):
    """Parcelas de um acordo/recebimento de um processo, preenchidas aos
    poucos ao longo do processo (planilha importada na tela de cadastro/
    edição, ou digitadas manualmente).

    As colunas espelham a planilha usada pelo escritório:
    Parcela, Vencimento, Valor da Parcela, Honorários Êxito, Sucumbência,
    Valor Recebido, Data Recebimento, Valor Pago Adv, Data Pagto Adv."""
    __tablename__ = "acordos_recebimento"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    parcela = db.Column(db.String(30))
    vencimento = db.Column(db.Date)
    valor_parcela = db.Column(db.Numeric(14, 2))
    honorarios_exito = db.Column(db.Numeric(14, 2))
    sucumbencia = db.Column(db.Numeric(14, 2))

    # Preenchidos aos poucos, conforme o pagamento acontece.
    valor_recebido = db.Column(db.Numeric(14, 2))
    data_recebimento = db.Column(db.Date)
    valor_pago_adv = db.Column(db.Numeric(14, 2))
    data_pagto_adv = db.Column(db.Date)

    # Situação da parcela, editável na tela: 'pendente' (vermelho) ou
    # 'pago' (verde).
    situacao = db.Column(db.String(20), default="pendente")

    # Ordem em que a linha aparece na tabela (mantém a ordem da planilha).
    ordem = db.Column(db.Integer, default=0)


class PedidoCivel(db.Model):
    """Pedidos/requerimentos marcados no processo cível (ex.: cancelamento
    da compra, indenização por danos morais, tutela antecipada etc.)."""
    __tablename__ = "pedidos_civeis"

    id = db.Column(db.Integer, primary_key=True)
    processo_id = db.Column(db.Integer, db.ForeignKey("processos.id"), nullable=False)

    descricao = db.Column(db.String(120), nullable=False)


class Licitacao(db.Model):
    """Processo licitatório (pregão, concorrência, dispensa etc.). É uma
    tabela própria, separada de Processo, porque os dados são outros: órgão
    licitante, edital, UASG, objeto..."""
    __tablename__ = "licitacoes"

    id = db.Column(db.Integer, primary_key=True)

    # Tipo de processo: chave de TIPOS_LICITACAO (app.py), ex. "pregao_eletronico"
    tipo_processo = db.Column(db.String(40), nullable=False)
    # A empresa participa da licitação? "sim" ou "nao"
    participacao = db.Column(db.String(3), nullable=False)
    # Quando participacao == "nao": chave de JUSTIFICATIVAS_NAO_PARTICIPACAO (app.py)
    justificativa_nao_participacao = db.Column(db.String(30))

    # --- Dados do órgão licitante ---
    edital = db.Column(db.String(60), nullable=False)
    processo_administrativo = db.Column(db.String(60))
    uasg = db.Column(db.String(20))
    ano_licitacao = db.Column(db.Integer)
    orgao_licitante = db.Column(db.String(200), nullable=False)
    telefone = db.Column(db.String(30))
    telefone_2 = db.Column(db.String(30))
    email = db.Column(db.String(120))
    endereco = db.Column(db.String(250))
    municipio = db.Column(db.String(100))
    estado = db.Column(db.String(40))
    uf = db.Column(db.String(2))

    # Objeto: chave de OBJETOS_LICITACAO (app.py), ex. "aparelho_auditivo"
    objeto = db.Column(db.String(40), nullable=False)

    # --- Fase inicial - acompanhamento ---
    data_licitacao = db.Column(db.Date)
    horario_licitacao = db.Column(db.String(5))  # "HH:MM"
    # Plataforma: endereço da lista PLATAFORMAS_LICITACAO (app.py) ou "outros"
    plataforma = db.Column(db.String(100))
    plataforma_outra = db.Column(db.String(100))  # nome digitado quando plataforma = "outros"
    # Tipo de disputa: chave de TIPOS_DISPUTA (app.py), ex. "aberto_e_fechado"
    tipo_disputa = db.Column(db.String(30))

    proxima_data_acompanhamento = db.Column(db.Date)
    proximo_horario_acompanhamento = db.Column(db.String(5))
    ultima_data_acompanhamento = db.Column(db.Date)
    ultimo_horario_acompanhamento = db.Column(db.String(5))
    penultima_data_acompanhamento = db.Column(db.Date)
    penultimo_horario_acompanhamento = db.Column(db.String(5))

    # --- Esclarecimento / impugnação / recursos / contrarrazão ---
    # "sim" ou "nao" (vazio = não informado). O resultado é uma chave de
    # RESULTADOS_LICITACAO (app.py) e só vale quando a resposta é "sim".
    esclarecimento = db.Column(db.String(3))
    impugnacao = db.Column(db.String(3))
    impugnacao_resultado = db.Column(db.String(25))
    recursos = db.Column(db.String(3))
    recursos_resultado = db.Column(db.String(25))
    contrarrazao = db.Column(db.String(3))
    contrarrazao_resultado = db.Column(db.String(25))

    # Resumo do processo e informação sobre obrigatoriedade
    resumo_processo = db.Column(db.Text)

    # --- Custo obrigatório ---
    # Quantidades "para cada AASI" (aparelho de amplificação sonora individual)
    pilhas_por_aasi = db.Column(db.Integer)  # pilhas (cartelas)
    desumidificador_por_aasi = db.Column(db.Integer)
    receptor_por_aasi = db.Column(db.Integer)
    massa_dreve = db.Column(db.String(100))
    # "sim" ou "nao" (vazio = não informado)
    molde = db.Column(db.String(3))
    adaptacao_aberta = db.Column(db.String(3))
    apoio_local = db.Column(db.String(3))
    # Garantia do produto: quantidade + unidade ("ano" ou "mes")
    garantia_produto = db.Column(db.Integer)
    garantia_produto_unidade = db.Column(db.String(3))

    # --- Garantia da licitação ---
    garantia_licitacao = db.Column(db.String(3))  # "sim" ou "nao"
    garantia_qual = db.Column(db.String(200))  # qual garantia, quando "sim"

    # --- Dados da contratação ---
    data_homologacao = db.Column(db.Date)
    data_adjudicacao = db.Column(db.Date)
    valor_total_contrato = db.Column(db.Numeric(14, 2))
    # Alteração manual do valor do contrato (o valor_total_contrato continua sendo o
    # calculado pela Planilha Resumo; os dois ficam registrados).
    valor_contrato_alterado = db.Column(db.Numeric(14, 2))
    justificativa_alteracao_valor = db.Column(db.Text)
    numero_contrato = db.Column(db.String(60))
    numero_ata = db.Column(db.String(60))
    contrato_numero_processo = db.Column(db.String(60))
    data_assinatura_contrato = db.Column(db.Date)
    vigencia_inicial = db.Column(db.Date)
    vigencia_final = db.Column(db.Date)
    prazo_contratual = db.Column(db.String(60))  # texto livre, ex.: "12 meses"

    # --- Dados de faturamento ---
    id_cliente = db.Column(db.String(40))
    cliente = db.Column(db.String(200))
    cnpj = db.Column(db.String(18))  # "00.000.000/0000-00"
    endereco_faturamento = db.Column(db.String(250))
    endereco_entrega = db.Column(db.String(250))

    # --- Responsáveis (nome, telefone e e-mail de cada um) ---
    resp_fono_nome = db.Column(db.String(120))
    resp_fono_telefone = db.Column(db.String(30))
    resp_fono_email = db.Column(db.String(120))
    resp_orgao_nome = db.Column(db.String(120))
    resp_orgao_telefone = db.Column(db.String(30))
    resp_orgao_email = db.Column(db.String(120))
    resp_envio_nome = db.Column(db.String(120))
    resp_envio_telefone = db.Column(db.String(30))
    resp_envio_email = db.Column(db.String(120))

    data_cadastro = db.Column(db.DateTime, default=db.func.now())

    aditivos = db.relationship(
        "LicitacaoAditivo", backref="licitacao", cascade="all, delete-orphan",
        order_by="LicitacaoAditivo.ordem",
    )
    itens = db.relationship(
        "LicitacaoItem", backref="licitacao", cascade="all, delete-orphan",
        order_by="LicitacaoItem.ordem",
    )
    resumos = db.relationship(
        "LicitacaoResumo", backref="licitacao", cascade="all, delete-orphan",
        order_by="LicitacaoResumo.ordem",
    )


class LicitacaoAditivo(db.Model):
    """Aditivo contratual de uma licitação (1º, 2º, 3º...). Pode haver
    quantos forem necessários; a posição vem de "ordem"."""
    __tablename__ = "licitacao_aditivos"

    id = db.Column(db.Integer, primary_key=True)
    licitacao_id = db.Column(db.Integer, db.ForeignKey("licitacoes.id"), nullable=False)
    ordem = db.Column(db.Integer, nullable=False, default=1)

    data_aditivo = db.Column(db.Date)
    data_final = db.Column(db.Date)


class LicitacaoItem(db.Model):
    """Linha da "Planilha Processo Licitatório": um item do edital com o
    que foi ofertado e o que o vencedor ofertou."""
    __tablename__ = "licitacao_itens"

    id = db.Column(db.Integer, primary_key=True)
    licitacao_id = db.Column(db.Integer, db.ForeignKey("licitacoes.id"), nullable=False)
    ordem = db.Column(db.Integer, nullable=False, default=1)

    item = db.Column(db.String(30))
    quantidade = db.Column(db.Integer)
    produto = db.Column(db.String(100))
    marca = db.Column(db.String(100))
    modelo = db.Column(db.String(100))
    codigo_produto = db.Column(db.String(60))
    unitario_inicial = db.Column(db.Numeric(14, 2))
    ultimo_lance_atomed = db.Column(db.Numeric(14, 2))
    valor_vencedor = db.Column(db.Numeric(14, 2))
    empresa_vencedora = db.Column(db.String(60))  # chave de EMPRESAS_VENCEDORAS (app.py)
    marca_vencedora = db.Column(db.String(100))
    modelo_vencedor = db.Column(db.String(100))
    # "ampla_participacao" ou "exclusivo_me_epp" (PARTICIPACAO_ITEM em app.py)
    tipo_participacao = db.Column(db.String(25))


class LicitacaoResumo(db.Model):
    """Linha da "Planilha Resumo Resultado Processo Licitatório"."""
    __tablename__ = "licitacao_resumos"

    id = db.Column(db.Integer, primary_key=True)
    licitacao_id = db.Column(db.Integer, db.ForeignKey("licitacoes.id"), nullable=False)
    ordem = db.Column(db.Integer, nullable=False, default=1)

    quantidade = db.Column(db.Integer)
    produto = db.Column(db.String(100))  # chave de PRODUTOS_RESUMO (app.py) ou o texto digitado na planilha do processo
    ticket_medio = db.Column(db.Numeric(14, 2))
    valor_total = db.Column(db.Numeric(14, 2))  # quantidade x ticket médio
    tipo_participacao = db.Column(db.String(25))  # chave de PARTICIPACAO_ITEM (app.py)
    empresa_vencedora = db.Column(db.String(60))