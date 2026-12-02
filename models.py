from datetime import datetime
from flask_sqlalchemy import SQLAlchemy
from flask_login import UserMixin
from werkzeug.security import generate_password_hash, check_password_hash

db = SQLAlchemy()

usuario_unidades = db.Table(
    "usuario_unidades",
    db.Column("usuario_id", db.Integer, db.ForeignKey("usuarios.id", ondelete="CASCADE"), primary_key=True),
    db.Column("unidade_id", db.Integer, db.ForeignKey("unidades.id", ondelete="CASCADE"), primary_key=True),
)

CARGOS_DISPONIVEIS = [
    "Técnico de Segurança do Trabalho",
    "Diretor(a)",
    "Gerente",
    "Supervisor",
    "Coordenador",
    "Enfermeiro",
    "Líder Administrativo",
]

CATEGORIAS_PADRAO = [
    "RISCO BIOLÓGICO",
    "MOBILIÁRIO",
    "RESÍDUOS",
    "ANÁLISE COMPORTAMENTAL",
    "COMBATE A SINISTROS",
    "INSTALAÇÕES ELÉTRICAS",
    "INFRAESTRUTURA",
    "GUARDA VOLUMES",
    "EDIFICAÇÃO",
    "SEGURANÇA QUÍMICA",
    "GERENCIAMENTO DE RESÍDUOS",
    "GERENCIAMENTO DE EQUIPAMENTOS DE PROTEÇÃO INDIVIDUAL",
    "GERENCIAMENTO DO COMBATE E PREVENÇÃO À SINISTROS",
    "COMISSÃO INTERNA DE PREVENÇÃO DE ACIDENTES",
    "SEGURANÇA CONTRA DENGUE",
]


class Unidade(db.Model):
    __tablename__ = "unidades"
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), unique=True, nullable=False)
    ativa = db.Column(db.Boolean, default=True)

    equipe_gestao = db.relationship("EquipeGestao", backref="unidade", cascade="all, delete-orphan", lazy=True)
    inspecoes = db.relationship("Inspecao", backref="unidade", cascade="all, delete-orphan", lazy=True)
    config_setores = db.relationship("UnidadeSetor", backref="unidade", cascade="all, delete-orphan", lazy=True)


class EquipeGestao(db.Model):
    __tablename__ = "equipe_gestao"
    id = db.Column(db.Integer, primary_key=True)
    unidade_id = db.Column(db.Integer, db.ForeignKey("unidades.id"), nullable=False)
    nome = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(150), nullable=False)


class Usuario(UserMixin, db.Model):
    __tablename__ = "usuarios"
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(150), unique=True, nullable=False)
    senha_hash = db.Column(db.String(256), nullable=False)

    perfil = db.Column(db.String(30), nullable=False, default="usuario")
    cargo = db.Column(db.String(80), nullable=False, default="Técnico de Segurança do Trabalho")
    tipo_vinculo = db.Column(db.String(30), nullable=False, default="responsavel")

    ver_todas_unidades = db.Column(db.Boolean, default=False)
    unidade_id = db.Column(db.Integer, db.ForeignKey("unidades.id"), nullable=True)
    unidades_vinculadas = db.relationship("Unidade", secondary=usuario_unidades, lazy="subquery")

    pode_realizar_inspecao = db.Column(db.Boolean, default=False)
    acesso_unidades = db.Column(db.Boolean, default=False)
    acesso_formulario = db.Column(db.Boolean, default=False)
    acesso_relatorios = db.Column(db.Boolean, default=True)
    acesso_configuracoes = db.Column(db.Boolean, default=True)

    ativo = db.Column(db.Boolean, default=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)

    def set_senha(self, senha):
        self.senha_hash = generate_password_hash(senha)

    def check_senha(self, senha):
        return check_password_hash(self.senha_hash, senha)

    @property
    def is_admin(self):
        return self.perfil == "admin"

    @property
    def pode_inspecionar(self):
        return self.is_admin or self.pode_realizar_inspecao

    def unidades_permitidas_ids(self):
        if self.is_admin or self.ver_todas_unidades:
            return None
        return [u.id for u in self.unidades_vinculadas]


class Setor(db.Model):
    __tablename__ = "setores"
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), unique=True, nullable=False)
    ordem = db.Column(db.Integer, default=1)
    ativo = db.Column(db.Boolean, default=True)

    perguntas = db.relationship("Pergunta", backref="setor", cascade="all, delete-orphan", lazy=True, order_by="Pergunta.ordem, Pergunta.id")


class Pergunta(db.Model):
    __tablename__ = "perguntas"
    id = db.Column(db.Integer, primary_key=True)
    setor_id = db.Column(db.Integer, db.ForeignKey("setores.id"), nullable=False)
    categoria = db.Column(db.String(120), nullable=False)
    texto = db.Column(db.Text, nullable=False)
    peso = db.Column(db.Integer, nullable=False, default=1)
    resposta_conforme = db.Column(db.String(10), nullable=False, default="SIM")  # SIM | NAO
    ordem = db.Column(db.Integer, default=1)
    ativa = db.Column(db.Boolean, default=True)


class UnidadeSetor(db.Model):
    """Define quais setores são aplicáveis em cada unidade."""
    __tablename__ = "unidade_setores"
    id = db.Column(db.Integer, primary_key=True)
    unidade_id = db.Column(db.Integer, db.ForeignKey("unidades.id", ondelete="CASCADE"), nullable=False)
    setor_id = db.Column(db.Integer, db.ForeignKey("setores.id", ondelete="CASCADE"), nullable=False)
    aplicavel = db.Column(db.Boolean, default=True)

    __table_args__ = (db.UniqueConstraint("unidade_id", "setor_id", name="uq_unidade_setor"),)

class UnidadePergunta(db.Model):
    """Define quais itens específicos são aplicáveis em cada unidade."""
    __tablename__ = "unidade_perguntas"
    id = db.Column(db.Integer, primary_key=True)
    unidade_id = db.Column(db.Integer, db.ForeignKey("unidades.id", ondelete="CASCADE"), nullable=False)
    pergunta_id = db.Column(db.Integer, db.ForeignKey("perguntas.id", ondelete="CASCADE"), nullable=False)
    aplicavel = db.Column(db.Boolean, default=True)

    __table_args__ = (db.UniqueConstraint("unidade_id", "pergunta_id", name="uq_unidade_pergunta"),)

class Inspecao(db.Model):
    __tablename__ = "inspecoes"
    id = db.Column(db.Integer, primary_key=True)
    unidade_id = db.Column(db.Integer, db.ForeignKey("unidades.id"), nullable=False)
    avaliador_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"), nullable=False)
    data_inspecao = db.Column(db.Date, nullable=False)
    nota_geral = db.Column(db.Float, nullable=False, default=0.0)
    observacoes_gerais = db.Column(db.Text, nullable=True)
    status = db.Column(db.String(20), nullable=False, default="finalizada")  # rascunho | finalizada
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)

    avaliador = db.relationship("Usuario", foreign_keys=[avaliador_id])
    respostas = db.relationship("RespostaInspecao", backref="inspecao", cascade="all, delete-orphan", lazy=True)
    comentarios_setor = db.relationship("ComentarioSetor", backref="inspecao", cascade="all, delete-orphan", lazy=True)


class RespostaInspecao(db.Model):
    __tablename__ = "respostas_inspecao"
    id = db.Column(db.Integer, primary_key=True)
    inspecao_id = db.Column(db.Integer, db.ForeignKey("inspecoes.id"), nullable=False)
    pergunta_id = db.Column(db.Integer, db.ForeignKey("perguntas.id"), nullable=False)
    resposta = db.Column(db.String(10), nullable=False)  # SIM | NAO | NA
    conforme = db.Column(db.Boolean, nullable=True)
    pontos_perdidos = db.Column(db.Integer, default=0)
    observacao = db.Column(db.Text, nullable=True)

    pergunta = db.relationship("Pergunta")
    fotos = db.relationship("FotoApontamento", backref="resposta_item", cascade="all, delete-orphan", lazy=True)


class ComentarioSetor(db.Model):
    __tablename__ = "comentarios_setor"
    id = db.Column(db.Integer, primary_key=True)
    inspecao_id = db.Column(db.Integer, db.ForeignKey("inspecoes.id"), nullable=False)
    setor_id = db.Column(db.Integer, db.ForeignKey("setores.id"), nullable=False)
    nota_setor = db.Column(db.Float, nullable=False, default=100.0)
    comentario = db.Column(db.Text, nullable=True)

    setor = db.relationship("Setor")


class FotoApontamento(db.Model):
    """Armazena múltiplas fotos (já marcadas com círculo vermelho) para cada não conformidade."""
    __tablename__ = "fotos_apontamento"
    id = db.Column(db.Integer, primary_key=True)
    resposta_id = db.Column(db.Integer, db.ForeignKey("respostas_inspecao.id", ondelete="CASCADE"), nullable=False)
    caminho_arquivo = db.Column(db.String(255), nullable=False)
    legenda = db.Column(db.String(200), nullable=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)