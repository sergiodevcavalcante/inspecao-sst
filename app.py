import os
import io
import base64
import uuid
import json
import zipfile
from datetime import datetime, date, timedelta
from functools import wraps
from collections import defaultdict
from dotenv import load_dotenv
from flask import Flask, render_template, request, redirect, url_for, flash, abort, jsonify, send_file
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from flask_login import LoginManager, login_user, logout_user, login_required, current_user
from models import (
    db, Unidade, EquipeGestao, Usuario, Setor, Pergunta, UnidadeSetor, UnidadePergunta,
    Inspecao, RespostaInspecao, ComentarioSetor, FotoApontamento,
    CARGOS_DISPONIVEIS, CATEGORIAS_PADRAO
)

load_dotenv(override=True)

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "chave-local-inspecao-sst-2026")

db_url = os.getenv("DATABASE_URL", "")
if db_url.startswith("postgresql://"):
    db_url = db_url.replace("postgresql://", "postgresql+psycopg://", 1)

app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db.init_app(app)

login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Faça login para acessar o sistema."
login_manager.login_message_category = "warning"


@login_manager.user_loader
def load_user(user_id):
    return db.session.get(Usuario, int(user_id))


def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not current_user.is_authenticated or not current_user.is_admin:
            abort(403)
        return f(*args, **kwargs)
    return decorated


def modulo_required(flag_attr):
    def decorator(f):
        @wraps(f)
        def decorated(*args, **kwargs):
            if not current_user.is_authenticated:
                abort(403)
            if not current_user.is_admin and not getattr(current_user, flag_attr, False):
                abort(403)
            return f(*args, **kwargs)
        return decorated
    return decorator


def inicializar_banco():
    db.create_all()
    db.session.execute(
        db.text("ALTER TABLE inspecoes ADD COLUMN IF NOT EXISTS status VARCHAR(20) NOT NULL DEFAULT 'finalizada';")
    )
    db.session.commit()

    if not Unidade.query.first():
        db.session.add(Unidade(nome="AE Santo Amaro"))
        db.session.flush()

    if not Usuario.query.filter_by(email="admin@sst.com").first():
        admin = Usuario(
            nome="Sergio Cavalcante",
            email="admin@sst.com",
            perfil="admin",
            cargo="Técnico de Segurança do Trabalho",
            tipo_vinculo="responsavel",
            ver_todas_unidades=True,
            pode_realizar_inspecao=True,
            acesso_unidades=True,
            acesso_formulario=True,
            acesso_relatorios=True,
            acesso_configuracoes=True,
        )
        admin.set_senha("Admin@123")
        db.session.add(admin)

    db.session.commit()


with app.app_context():
    inicializar_banco()


@app.route("/health")
def health_check():
    return {"status": "ok"}, 200


@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        senha = request.form.get("senha", "")
        usuario = Usuario.query.filter_by(email=email, ativo=True).first()

        if usuario and usuario.check_senha(senha):
            login_user(usuario)
            return redirect(url_for("dashboard"))

        flash("E-mail ou senha inválidos, ou usuário desativado.", "danger")

    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))


@app.route("/")
@login_required
def dashboard():
    ids_permitidos = current_user.unidades_permitidas_ids()
    query_unidades = Unidade.query.filter_by(ativa=True).order_by(Unidade.nome.asc())
    if ids_permitidos is not None:
        query_unidades = query_unidades.filter(Unidade.id.in_(ids_permitidos)) if ids_permitidos else query_unidades.filter(db.false())

    unidades_ativas = query_unidades.all()
    total_unidades = len(unidades_ativas)
    total_usuarios = Usuario.query.filter_by(ativo=True).count()

    if ids_permitidos is None:
        total_inspecoes = Inspecao.query.filter_by(status="finalizada").count()
    else:
        total_inspecoes = (
            Inspecao.query.filter(Inspecao.unidade_id.in_(ids_permitidos), Inspecao.status == "finalizada").count()
            if ids_permitidos else 0
        )

    hoje = date.today()
    meses_pt = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
    mes_referencia_label = f"{meses_pt[hoje.month - 1]}/{hoje.year}"

    status_unidades = []
    grafico_labels = []
    grafico_medias = []

    for u in unidades_ativas:
        insps_u = (
            Inspecao.query.filter_by(unidade_id=u.id, status="finalizada")
            .order_by(Inspecao.data_inspecao.desc(), Inspecao.id.desc())
            .all()
        )
        media_u = round(sum(i.nota_geral for i in insps_u) / len(insps_u), 1) if insps_u else 0.0

        grafico_labels.append(u.nome)
        grafico_medias.append(media_u)

        insp_mes = next(
            (i for i in insps_u if i.data_inspecao.month == hoje.month and i.data_inspecao.year == hoje.year),
            None
        )
        ultima_insp = insps_u[0] if insps_u else None

        status_unidades.append({
            "id": u.id,
            "nome": u.nome,
            "realizada_mes": insp_mes is not None,
            "nota_mes": round(insp_mes.nota_geral, 1) if insp_mes else None,
            "inspecao_mes_id": insp_mes.id if insp_mes else None,
            "ultima_nota": round(ultima_insp.nota_geral, 1) if ultima_insp else None,
            "ultima_data": ultima_insp.data_inspecao.strftime("%d/%m/%Y") if ultima_insp else None,
            "media_geral": media_u,
        })

    media_rede = round(sum(grafico_medias) / len(grafico_medias), 1) if grafico_medias else 0.0

    return render_template(
        "dashboard.html",
        total_unidades=total_unidades,
        total_usuarios=total_usuarios,
        total_inspecoes=total_inspecoes,
        status_unidades=status_unidades,
        grafico_labels=grafico_labels,
        grafico_medias=grafico_medias,
        media_rede=media_rede,
        mes_referencia_label=mes_referencia_label,
    )


# --- MÓDULO: UNIDADES ---

@app.route("/unidades", methods=["GET", "POST"])
@login_required
@modulo_required("acesso_unidades")
def unidades():
    if request.method == "POST":
        if not current_user.is_admin:
            abort(403)
        nome = request.form.get("nome", "").strip()
        nomes_gestao = request.form.getlist("gestor_nome[]")
        emails_gestao = request.form.getlist("gestor_email[]")

        if not nome:
            flash("Informe o nome da unidade.", "danger")
            return redirect(url_for("unidades"))

        if Unidade.query.filter(db.func.lower(Unidade.nome) == nome.lower()).first():
            flash("Já existe uma unidade cadastrada com esse nome.", "warning")
            return redirect(url_for("unidades"))

        nova_unidade = Unidade(nome=nome, ativa=True)
        db.session.add(nova_unidade)
        db.session.flush()

        for g_nome, g_email in zip(nomes_gestao, emails_gestao):
            g_nome = g_nome.strip()
            g_email = g_email.strip().lower()
            if g_nome and g_email:
                db.session.add(EquipeGestao(unidade_id=nova_unidade.id, nome=g_nome, email=g_email))

        db.session.commit()
        flash(f"Unidade '{nome}' cadastrada com sucesso!", "success")
        return redirect(url_for("unidades"))

    ids_permitidos = current_user.unidades_permitidas_ids()
    query = Unidade.query.order_by(Unidade.nome)
    if ids_permitidos is not None:
        query = query.filter(Unidade.id.in_(ids_permitidos)) if ids_permitidos else query.filter(db.false())

    return render_template("unidades.html", unidades=query.all())


@app.route("/unidades/<int:unidade_id>/editar", methods=["POST"])
@login_required
@admin_required
def editar_unidade(unidade_id):
    unidade = Unidade.query.get_or_404(unidade_id)
    nome = request.form.get("nome", "").strip()
    nomes_gestao = request.form.getlist("gestor_nome[]")
    emails_gestao = request.form.getlist("gestor_email[]")

    if not nome:
        flash("O nome da unidade não pode ficar vazio.", "danger")
        return redirect(url_for("unidades"))

    duplicada = Unidade.query.filter(db.func.lower(Unidade.nome) == nome.lower(), Unidade.id != unidade.id).first()
    if duplicada:
        flash("Já existe outra unidade com esse nome.", "warning")
        return redirect(url_for("unidades"))

    unidade.nome = nome
    EquipeGestao.query.filter_by(unidade_id=unidade.id).delete()
    for g_nome, g_email in zip(nomes_gestao, emails_gestao):
        g_nome = g_nome.strip()
        g_email = g_email.strip().lower()
        if g_nome and g_email:
            db.session.add(EquipeGestao(unidade_id=unidade.id, nome=g_nome, email=g_email))

    db.session.commit()
    flash(f"Unidade '{unidade.nome}' atualizada com sucesso!", "success")
    return redirect(url_for("unidades"))


@app.route("/unidades/<int:unidade_id>/toggle", methods=["POST"])
@login_required
@admin_required
def toggle_unidade(unidade_id):
    unidade = Unidade.query.get_or_404(unidade_id)
    unidade.ativa = not unidade.ativa
    db.session.commit()
    status_txt = "ativada" if unidade.ativa else "desativada"
    flash(f"Unidade '{unidade.nome}' {status_txt}.", "info")
    return redirect(url_for("unidades"))


@app.route("/api/unidades/<int:unidade_id>/inspecoes")
@login_required
def api_inspecoes_unidade(unidade_id):
    Unidade.query.get_or_404(unidade_id)
    ids_permitidos = current_user.unidades_permitidas_ids()
    if ids_permitidos is not None and unidade_id not in ids_permitidos:
        abort(403)

    data_inicio_str = request.args.get("data_inicio", "").strip()
    data_fim_str = request.args.get("data_fim", "").strip()

    hoje = date.today()
    if data_inicio_str and data_fim_str:
        try:
            data_inicio = datetime.strptime(data_inicio_str, "%Y-%m-%d").date()
            data_fim = datetime.strptime(data_fim_str, "%Y-%m-%d").date()
        except ValueError:
            return jsonify({"erro": "Datas inválidas"}), 400
    else:
        data_fim = hoje
        data_inicio = hoje - timedelta(days=365)

    inspecoes = (
        Inspecao.query.filter(
            Inspecao.unidade_id == unidade_id,
            Inspecao.status == "finalizada",
            Inspecao.data_inspecao >= data_inicio,
            Inspecao.data_inspecao <= data_fim,
        )
        .order_by(Inspecao.data_inspecao.asc(), Inspecao.id.asc())
        .all()
    )

    meses_pt = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
    dados = []
    for insp in inspecoes:
        label_mes = f"{meses_pt[insp.data_inspecao.month - 1]}/{str(insp.data_inspecao.year)[2:]}"
        dados.append({
            "id": insp.id,
            "label": label_mes,
            "data_completa": insp.data_inspecao.strftime("%d/%m/%Y"),
            "nota": round(insp.nota_geral, 1),
            "avaliador": insp.avaliador.nome if insp.avaliador else "-",
            "url": url_for("ver_inspecao", inspecao_id=insp.id),
        })

    media = round(sum(d["nota"] for d in dados) / len(dados), 1) if dados else 0.0
    return jsonify({
        "data_inicio": data_inicio.strftime("%Y-%m-%d"),
        "data_fim": data_fim.strftime("%Y-%m-%d"),
        "total": len(dados),
        "media": media,
        "itens": dados,
    })


# --- MÓDULO: GESTÃO DE USUÁRIOS (SOMENTE ADMIN) ---

@app.route("/usuarios", methods=["GET", "POST"])
@login_required
@admin_required
def gestao_usuarios():
    if request.method == "POST":
        nome = request.form.get("nome", "").strip()
        email = request.form.get("email", "").strip().lower()
        senha = request.form.get("senha", "").strip()
        cargo = request.form.get("cargo", "Técnico de Segurança do Trabalho").strip()
        tipo_vinculo = request.form.get("tipo_vinculo", "responsavel")
        is_admin = "is_admin" in request.form

        ver_todas = is_admin or ("ver_todas_unidades" in request.form)
        unidades_ids = [int(uid) for uid in request.form.getlist("unidades_ids[]")]

        if not nome or not email or not senha:
            flash("Preencha nome, e-mail e senha.", "danger")
            return redirect(url_for("gestao_usuarios"))

        if Usuario.query.filter_by(email=email).first():
            flash("Já existe um usuário cadastrado com esse e-mail.", "warning")
            return redirect(url_for("gestao_usuarios"))

        if not ver_todas and not unidades_ids:
            flash("Selecione ao menos uma unidade ou marque 'Pode visualizar todas as unidades'.", "warning")
            return redirect(url_for("gestao_usuarios"))

        novo_usuario = Usuario(
            nome=nome,
            email=email,
            perfil="admin" if is_admin else "usuario",
            cargo=cargo,
            tipo_vinculo=tipo_vinculo,
            ver_todas_unidades=ver_todas,
            pode_realizar_inspecao=is_admin or ("pode_realizar_inspecao" in request.form),
            acesso_unidades=is_admin or ("acesso_unidades" in request.form),
            acesso_formulario=is_admin or ("acesso_formulario" in request.form),
            acesso_relatorios=is_admin or ("acesso_relatorios" in request.form),
            acesso_configuracoes=is_admin or ("acesso_configuracoes" in request.form),
            ativo=True,
        )
        novo_usuario.set_senha(senha)

        if unidades_ids:
            novo_usuario.unidades_vinculadas = Unidade.query.filter(Unidade.id.in_(unidades_ids)).all()

        db.session.add(novo_usuario)
        db.session.commit()
        flash(f"Usuário '{nome}' cadastrado com sucesso!", "success")
        return redirect(url_for("gestao_usuarios"))

    lista_usuarios = Usuario.query.order_by(Usuario.nome).all()
    lista_unidades = Unidade.query.filter_by(ativa=True).order_by(Unidade.nome).all()
    return render_template(
        "usuarios.html",
        usuarios=lista_usuarios,
        unidades=lista_unidades,
        cargos=CARGOS_DISPONIVEIS,
    )


@app.route("/usuarios/<int:user_id>/editar", methods=["POST"])
@login_required
@admin_required
def editar_usuario(user_id):
    usuario = Usuario.query.get_or_404(user_id)
    nome = request.form.get("nome", "").strip()
    email = request.form.get("email", "").strip().lower()
    nova_senha = request.form.get("senha", "").strip()
    cargo = request.form.get("cargo", usuario.cargo).strip()
    tipo_vinculo = request.form.get("tipo_vinculo", "responsavel")
    is_admin = "is_admin" in request.form

    if usuario.id == current_user.id:
        is_admin = True

    ver_todas = is_admin or ("ver_todas_unidades" in request.form)
    unidades_ids = [int(uid) for uid in request.form.getlist("unidades_ids[]")]

    if not nome or not email:
        flash("Nome e e-mail são obrigatórios.", "danger")
        return redirect(url_for("gestao_usuarios"))

    duplicado = Usuario.query.filter(Usuario.email == email, Usuario.id != usuario.id).first()
    if duplicado:
        flash("Este e-mail já está em uso por outro usuário.", "warning")
        return redirect(url_for("gestao_usuarios"))

    if not ver_todas and not unidades_ids:
        flash("Selecione ao menos uma unidade ou marque 'Pode visualizar todas as unidades'.", "warning")
        return redirect(url_for("gestao_usuarios"))

    usuario.nome = nome
    usuario.email = email
    usuario.perfil = "admin" if is_admin else "usuario"
    usuario.cargo = cargo
    usuario.tipo_vinculo = tipo_vinculo
    usuario.ver_todas_unidades = ver_todas
    usuario.pode_realizar_inspecao = is_admin or ("pode_realizar_inspecao" in request.form)
    usuario.acesso_unidades = is_admin or ("acesso_unidades" in request.form)
    usuario.acesso_formulario = is_admin or ("acesso_formulario" in request.form)
    usuario.acesso_relatorios = is_admin or ("acesso_relatorios" in request.form)
    usuario.acesso_configuracoes = is_admin or ("acesso_configuracoes" in request.form)

    usuario.unidades_vinculadas = Unidade.query.filter(Unidade.id.in_(unidades_ids)).all() if unidades_ids else []

    if nova_senha:
        usuario.set_senha(nova_senha)

    db.session.commit()
    flash(f"Permissões e dados de '{usuario.nome}' atualizados!", "success")
    return redirect(url_for("gestao_usuarios"))


@app.route("/usuarios/<int:user_id>/toggle", methods=["POST"])
@login_required
@admin_required
def toggle_usuario(user_id):
    usuario = Usuario.query.get_or_404(user_id)
    if usuario.id == current_user.id:
        flash("Você não pode desativar o seu próprio usuário.", "warning")
    else:
        usuario.ativo = not usuario.ativo
        db.session.commit()
        status_txt = "ativado" if usuario.ativo else "desativado"
        flash(f"Usuário '{usuario.nome}' {status_txt}.", "info")
    return redirect(url_for("gestao_usuarios"))


# --- MÓDULO: REALIZAR, RASCUNHO E EDITAR INSPEÇÃO ---

def _montar_estrutura_formulario(unidade_id):
    setores_desativados = {
        cfg.setor_id for cfg in UnidadeSetor.query.filter_by(unidade_id=unidade_id, aplicavel=False).all()
    }
    perguntas_desativadas = {
        cfg.pergunta_id for cfg in UnidadePergunta.query.filter_by(unidade_id=unidade_id, aplicavel=False).all()
    }

    setores_db = Setor.query.filter_by(ativo=True).order_by(Setor.ordem.asc(), Setor.id.asc()).all()
    estrutura_formulario = []

    for s in setores_db:
        if s.id in setores_desativados:
            continue
        itens_validos = [p for p in s.perguntas if p.ativa and p.id not in perguntas_desativadas]
        if not itens_validos:
            continue

        categorias_agrupadas = []
        mapa_cat = {}
        for p in itens_validos:
            if p.categoria not in mapa_cat:
                grupo = {"nome": p.categoria, "perguntas": []}
                mapa_cat[p.categoria] = grupo
                categorias_agrupadas.append(grupo)
            mapa_cat[p.categoria]["perguntas"].append(p)

        estrutura_formulario.append({
            "setor": s,
            "categorias": categorias_agrupadas,
            "total_itens": len(itens_validos),
        })
    return estrutura_formulario, setores_desativados, perguntas_desativadas


def _buscar_inspecao_no_mes(unidade_id, data_ref, status_alvo="finalizada", ignorar_id=None):
    q = Inspecao.query.filter(
        Inspecao.unidade_id == unidade_id,
        Inspecao.status == status_alvo,
        db.extract("year", Inspecao.data_inspecao) == data_ref.year,
        db.extract("month", Inspecao.data_inspecao) == data_ref.month,
    )
    if ignorar_id:
        q = q.filter(Inspecao.id != ignorar_id)
    return q.first()


def _gravar_dados_inspecao(inspecao_obj, data_insp, observacoes_gerais, status_final):
    inspecao_obj.data_inspecao = data_insp
    inspecao_obj.observacoes_gerais = observacoes_gerais or None
    inspecao_obj.status = status_final

    _, setores_desativados, perguntas_desativadas = _montar_estrutura_formulario(inspecao_obj.unidade_id)
    setores_ativos = (
        Setor.query.filter(Setor.ativo.is_(True), ~Setor.id.in_(setores_desativados))
        .order_by(Setor.ordem.asc(), Setor.id.asc())
        .all()
        if setores_desativados
        else Setor.query.filter_by(ativo=True).order_by(Setor.ordem.asc(), Setor.id.asc()).all()
    )

    fotos_existentes_por_id = {}
    for resp_antiga in inspecao_obj.respostas:
        for ft in resp_antiga.fotos:
            fotos_existentes_por_id[ft.id] = ft.caminho_arquivo

    ComentarioSetor.query.filter_by(inspecao_id=inspecao_obj.id).delete()
    RespostaInspecao.query.filter_by(inspecao_id=inspecao_obj.id).delete()
    db.session.flush()

    pasta_uploads = os.path.join(app.root_path, "static", "uploads", "inspecoes")
    os.makedirs(pasta_uploads, exist_ok=True)

    total_pontos_possiveis_geral = 0
    total_pontos_obtidos_geral = 0

    for setor in setores_ativos:
        pontos_possiveis_setor = 0
        pontos_obtidos_setor = 0
        perguntas_setor = [p for p in setor.perguntas if p.ativa and p.id not in perguntas_desativadas]

        for p in perguntas_setor:
            resp_raw = request.form.get(f"resp_{p.id}", "").strip().upper()
            if resp_raw not in ("SIM", "NAO", "NA"):
                resp = "PENDENTE" if status_final == "rascunho" else "NA"
            else:
                resp = resp_raw

            obs_item = request.form.get(f"obs_{p.id}", "").strip()

            if resp in ("NA", "PENDENTE"):
                conforme = None
                pontos_perdidos = 0
            else:
                conforme = (resp == p.resposta_conforme)
                pontos_possiveis_setor += p.peso
                total_pontos_possiveis_geral += p.peso
                if conforme:
                    pontos_obtidos_setor += p.peso
                    total_pontos_obtidos_geral += p.peso
                    pontos_perdidos = 0
                else:
                    pontos_perdidos = p.peso

            resp_obj = RespostaInspecao(
                inspecao_id=inspecao_obj.id,
                pergunta_id=p.id,
                resposta=resp,
                conforme=conforme,
                pontos_perdidos=pontos_perdidos,
                observacao=obs_item if (conforme is False and obs_item) else None,
            )
            db.session.add(resp_obj)
            db.session.flush()

            if conforme is False:
                ids_mantidos = request.form.getlist(f"fotos_existentes_{p.id}[]")
                for fid_str in ids_mantidos:
                    fid = int(fid_str)
                    if fid in fotos_existentes_por_id:
                        db.session.add(
                            FotoApontamento(
                                resposta_id=resp_obj.id,
                                caminho_arquivo=fotos_existentes_por_id[fid],
                            )
                        )

                fotos_b64 = request.form.getlist(f"fotos_item_{p.id}[]")
                for b64_str in fotos_b64:
                    if "," in b64_str:
                        header, encoded = b64_str.split(",", 1)
                        ext = "png" if "png" in header else "jpg"
                        nome_arquivo = f"insp_{inspecao_obj.id}_p_{p.id}_{uuid.uuid4().hex[:8]}.{ext}"
                        caminho_fisico = os.path.join(pasta_uploads, nome_arquivo)
                        with open(caminho_fisico, "wb") as f_img:
                            f_img.write(base64.b64decode(encoded))

                        db.session.add(
                            FotoApontamento(
                                resposta_id=resp_obj.id,
                                caminho_arquivo=f"uploads/inspecoes/{nome_arquivo}",
                            )
                        )

        nota_setor = (
            round((pontos_obtidos_setor / pontos_possiveis_setor) * 100, 1)
            if pontos_possiveis_setor > 0
            else 100.0
        )
        comentario_setor = request.form.get(f"comentario_setor_{setor.id}", "").strip()
        db.session.add(
            ComentarioSetor(
                inspecao_id=inspecao_obj.id,
                setor_id=setor.id,
                nota_setor=nota_setor,
                comentario=comentario_setor or None,
            )
        )

    inspecao_obj.nota_geral = (
        round((total_pontos_obtidos_geral / total_pontos_possiveis_geral) * 100, 1)
        if total_pontos_possiveis_geral > 0
        else 100.0
    )


@app.route("/inspecao/nova", methods=["GET", "POST"])
@login_required
@modulo_required("pode_realizar_inspecao")
def realizar_inspecao():
    ids_permitidos = current_user.unidades_permitidas_ids()
    query_unidades = Unidade.query.filter_by(ativa=True).order_by(Unidade.nome.asc())
    if ids_permitidos is not None:
        query_unidades = query_unidades.filter(Unidade.id.in_(ids_permitidos)) if ids_permitidos else query_unidades.filter(db.false())
    unidades = query_unidades.all()

    if not unidades:
        flash("Nenhuma unidade ativa disponível para o seu usuário realizar inspeção.", "warning")
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        unidade_id = request.form.get("unidade_id", type=int)
        rascunho_id = request.form.get("rascunho_id", type=int)
        acao = request.form.get("acao", "finalizar")
        data_str = request.form.get("data_inspecao", "").strip()
        observacoes_gerais = request.form.get("observacoes_gerais", "").strip()

        if not unidade_id or (ids_permitidos is not None and unidade_id not in ids_permitidos):
            abort(403)

        try:
            data_insp = datetime.strptime(data_str, "%Y-%m-%d").date() if data_str else date.today()
        except ValueError:
            data_insp = date.today()

        insp_existente_mes = _buscar_inspecao_no_mes(unidade_id, data_insp, status_alvo="finalizada")
        if insp_existente_mes:
            flash(
                f"A unidade '{insp_existente_mes.unidade.nome}' já possui uma inspeção finalizada em "
                f"{data_insp.strftime('%m/%Y')}. Não é permitido duplicar inspeções no mesmo mês.",
                "warning",
            )
            return redirect(url_for("ver_inspecao", inspecao_id=insp_existente_mes.id))

        status_db = "rascunho" if acao == "rascunho" else "finalizada"

        inspecao_obj = None
        if rascunho_id:
            inspecao_obj = Inspecao.query.filter_by(id=rascunho_id, status="rascunho").first()

        if not inspecao_obj:
            inspecao_obj = Inspecao(
                unidade_id=unidade_id,
                avaliador_id=current_user.id,
                data_inspecao=data_insp,
                nota_geral=100.0,
                status=status_db,
            )
            db.session.add(inspecao_obj)
            db.session.flush()

        _gravar_dados_inspecao(inspecao_obj, data_insp, observacoes_gerais, status_db)
        db.session.commit()

        if status_db == "rascunho":
            flash("Rascunho salvo com sucesso! Você pode continuar esta inspeção a qualquer momento.", "info")
            return redirect(url_for("realizar_inspecao", unidade_id=unidade_id, rascunho_id=inspecao_obj.id))

        flash(f"Inspeção finalizada com sucesso! Nota Geral: {inspecao_obj.nota_geral:.1f}%", "success")
        return redirect(url_for("ver_inspecao", inspecao_id=inspecao_obj.id))

    query_rascunhos = Inspecao.query.filter_by(status="rascunho").order_by(Inspecao.criado_em.desc())
    if ids_permitidos is not None:
        query_rascunhos = query_rascunhos.filter(Inspecao.unidade_id.in_(ids_permitidos))
    rascunhos_abertos = query_rascunhos.all()

    rascunho_id = request.args.get("rascunho_id", type=int)
    rascunho_atual = None
    if rascunho_id:
        rascunho_atual = Inspecao.query.filter_by(id=rascunho_id, status="rascunho").first()

    unidade_sel_id = rascunho_atual.unidade_id if rascunho_atual else request.args.get("unidade_id", type=int)
    ids_validos = [u.id for u in unidades]
    if not unidade_sel_id or unidade_sel_id not in ids_validos:
        unidade_sel_id = unidades[0].id

    hoje = date.today()
    inspecao_mes_existente = _buscar_inspecao_no_mes(unidade_sel_id, hoje, status_alvo="finalizada")

    estrutura_formulario, _, _ = _montar_estrutura_formulario(unidade_sel_id)

    respostas_pre = {}
    comentarios_pre = {}
    if rascunho_atual:
        for r in rascunho_atual.respostas:
            respostas_pre[r.pergunta_id] = {
                "resposta": r.resposta,
                "observacao": r.observacao or "",
                "fotos": [{"id": f.id, "caminho": f.caminho_arquivo} for f in r.fotos],
            }
        for c in rascunho_atual.comentarios_setor:
            comentarios_pre[c.setor_id] = c.comentario or ""

    return render_template(
        "realizar_inspecao.html",
        unidades=unidades,
        unidade_sel_id=unidade_sel_id,
        estrutura=estrutura_formulario,
        hoje=rascunho_atual.data_inspecao.strftime("%Y-%m-%d") if rascunho_atual else hoje.strftime("%Y-%m-%d"),
        rascunhos_abertos=rascunhos_abertos,
        rascunho_atual=rascunho_atual,
        inspecao_editando=None,
        inspecao_mes_existente=inspecao_mes_existente,
        respostas_pre=respostas_pre,
        comentarios_pre=comentarios_pre,
    )


@app.route("/inspecao/<int:inspecao_id>/editar", methods=["GET", "POST"])
@login_required
@admin_required
def editar_inspecao_admin(inspecao_id):
    inspecao = Inspecao.query.get_or_404(inspecao_id)
    unidades = Unidade.query.filter_by(ativa=True).order_by(Unidade.nome.asc()).all()

    if request.method == "POST":
        data_str = request.form.get("data_inspecao", "").strip()
        observacoes_gerais = request.form.get("observacoes_gerais", "").strip()
        try:
            data_insp = datetime.strptime(data_str, "%Y-%m-%d").date() if data_str else inspecao.data_inspecao
        except ValueError:
            data_insp = inspecao.data_inspecao

        duplicada = _buscar_inspecao_no_mes(
            inspecao.unidade_id, data_insp, status_alvo="finalizada", ignorar_id=inspecao.id
        )
        if duplicada:
            flash(
                f"Já existe outra inspeção finalizada para '{inspecao.unidade.nome}' em {data_insp.strftime('%m/%Y')}.",
                "warning",
            )
            return redirect(url_for("editar_inspecao_admin", inspecao_id=inspecao.id))

        _gravar_dados_inspecao(inspecao, data_insp, observacoes_gerais, "finalizada")
        db.session.commit()
        flash(f"Inspeção #{inspecao.id} atualizada pelo Administrador! Nova nota: {inspecao.nota_geral:.1f}%", "success")
        return redirect(url_for("ver_inspecao", inspecao_id=inspecao.id))

    estrutura_formulario, _, _ = _montar_estrutura_formulario(inspecao.unidade_id)
    respostas_pre = {}
    comentarios_pre = {}
    for r in inspecao.respostas:
        respostas_pre[r.pergunta_id] = {
            "resposta": r.resposta,
            "observacao": r.observacao or "",
            "fotos": [{"id": f.id, "caminho": f.caminho_arquivo} for f in r.fotos],
        }
    for c in inspecao.comentarios_setor:
        comentarios_pre[c.setor_id] = c.comentario or ""

    return render_template(
        "realizar_inspecao.html",
        unidades=unidades,
        unidade_sel_id=inspecao.unidade_id,
        estrutura=estrutura_formulario,
        hoje=inspecao.data_inspecao.strftime("%Y-%m-%d"),
        rascunhos_abertos=[],
        rascunho_atual=None,
        inspecao_editando=inspecao,
        inspecao_mes_existente=None,
        respostas_pre=respostas_pre,
        comentarios_pre=comentarios_pre,
    )


@app.route("/inspecao/rascunho/<int:rascunho_id>/excluir", methods=["POST"])
@login_required
@modulo_required("pode_realizar_inspecao")
def excluir_rascunho(rascunho_id):
    rascunho = Inspecao.query.filter_by(id=rascunho_id, status="rascunho").first_or_404()
    ids_permitidos = current_user.unidades_permitidas_ids()
    if ids_permitidos is not None and rascunho.unidade_id not in ids_permitidos:
        abort(403)
    db.session.delete(rascunho)
    db.session.commit()
    flash("Rascunho descartado com sucesso.", "info")
    return redirect(url_for("realizar_inspecao"))


@app.route("/inspecao/<int:inspecao_id>")
@login_required
def ver_inspecao(inspecao_id):
    inspecao = Inspecao.query.get_or_404(inspecao_id)
    if inspecao.status == "rascunho":
        return redirect(url_for("realizar_inspecao", rascunho_id=inspecao.id))

    ids_permitidos = current_user.unidades_permitidas_ids()
    if ids_permitidos is not None and inspecao.unidade_id not in ids_permitidos:
        abort(403)

    nao_conformidades = [r for r in inspecao.respostas if r.conforme is False]
    return render_template(
        "ver_inspecao.html",
        inspecao=inspecao,
        nao_conformidades=nao_conformidades,
    )


# --- MÓDULO: CONFIGURAR FORMULÁRIO ---

@app.route("/formulario")
@login_required
@modulo_required("acesso_formulario")
def configurar_formulario():
    setores = Setor.query.order_by(Setor.ordem.asc(), Setor.id.asc()).all()
    unidades = Unidade.query.filter_by(ativa=True).order_by(Unidade.nome.asc()).all()

    unidade_sel_id = request.args.get("unidade_id", type=int)
    if not unidade_sel_id and unidades:
        unidade_sel_id = unidades[0].id

    mapa_setores_unidade = {s.id: True for s in setores}
    mapa_perguntas_unidade = {p.id: True for s in setores for p in s.perguntas}

    if unidade_sel_id:
        for cfg in UnidadeSetor.query.filter_by(unidade_id=unidade_sel_id).all():
            mapa_setores_unidade[cfg.setor_id] = cfg.aplicavel
        for cfg_p in UnidadePergunta.query.filter_by(unidade_id=unidade_sel_id).all():
            mapa_perguntas_unidade[cfg_p.pergunta_id] = cfg_p.aplicavel

    categorias_db = [r[0] for r in db.session.query(Pergunta.categoria).distinct().all()]
    categorias = sorted(set(CATEGORIAS_PADRAO + categorias_db))

    return render_template(
        "formulario.html",
        setores=setores,
        unidades=unidades,
        unidade_sel_id=unidade_sel_id,
        mapa_setores_unidade=mapa_setores_unidade,
        mapa_perguntas_unidade=mapa_perguntas_unidade,
        categorias=categorias,
    )


@app.route("/formulario/aplicabilidade", methods=["POST"])
@login_required
@modulo_required("acesso_formulario")
def salvar_aplicabilidade_unidade():
    unidade_id = request.form.get("unidade_id", type=int)
    if not unidade_id:
        abort(400)

    setores_ativos_ids = {int(sid) for sid in request.form.getlist("setores_aplicaveis[]")}
    perguntas_ativas_ids = {int(pid) for pid in request.form.getlist("perguntas_aplicaveis[]")}

    for s in Setor.query.all():
        cfg = UnidadeSetor.query.filter_by(unidade_id=unidade_id, setor_id=s.id).first()
        if not cfg:
            cfg = UnidadeSetor(unidade_id=unidade_id, setor_id=s.id)
            db.session.add(cfg)
        cfg.aplicavel = (s.id in setores_ativos_ids)

    for p in Pergunta.query.all():
        cfg_p = UnidadePergunta.query.filter_by(unidade_id=unidade_id, pergunta_id=p.id).first()
        if not cfg_p:
            cfg_p = UnidadePergunta(unidade_id=unidade_id, pergunta_id=p.id)
            db.session.add(cfg_p)
        cfg_p.aplicavel = (p.id in perguntas_ativas_ids)

    db.session.commit()
    flash("Aplicabilidade de setores e itens da unidade salva com sucesso!", "success")
    return redirect(url_for("configurar_formulario", unidade_id=unidade_id, aba="escopo"))


@app.route("/formulario/setores/novo", methods=["POST"])
@login_required
@modulo_required("acesso_formulario")
def novo_setor():
    nome = request.form.get("nome", "").strip().upper()
    ordem = request.form.get("ordem", type=int) or (Setor.query.count() + 1)

    if not nome:
        flash("Informe o nome do setor.", "danger")
        return redirect(url_for("configurar_formulario"))

    if Setor.query.filter(db.func.lower(Setor.nome) == nome.lower()).first():
        flash("Já existe um setor com esse nome.", "warning")
        return redirect(url_for("configurar_formulario"))

    setor = Setor(nome=nome, ordem=ordem, ativo=True)
    db.session.add(setor)
    db.session.commit()
    flash(f"Setor '{nome}' incluído com sucesso!", "success")
    return redirect(url_for("configurar_formulario"))


@app.route("/formulario/setores/<int:setor_id>/toggle", methods=["POST"])
@login_required
@modulo_required("acesso_formulario")
def toggle_setor(setor_id):
    setor = Setor.query.get_or_404(setor_id)
    setor.ativo = not setor.ativo
    db.session.commit()
    flash(f"Setor '{setor.nome}' {'ativado' if setor.ativo else 'desativado'}.", "info")
    return redirect(url_for("configurar_formulario"))


@app.route("/formulario/perguntas/nova", methods=["POST"])
@login_required
@modulo_required("acesso_formulario")
def nova_pergunta():
    setor_id = request.form.get("setor_id", type=int)
    categoria = request.form.get("categoria", "").strip().upper()
    texto = request.form.get("texto", "").strip()
    peso = request.form.get("peso", type=int) or 1
    resposta_conforme = request.form.get("resposta_conforme", "SIM")

    if not setor_id or not categoria or not texto:
        flash("Preencha setor, categoria e texto da pergunta.", "danger")
        return redirect(url_for("configurar_formulario"))

    qtd_atual = Pergunta.query.filter_by(setor_id=setor_id).count()
    pergunta = Pergunta(
        setor_id=setor_id,
        categoria=categoria,
        texto=texto,
        peso=peso,
        resposta_conforme=resposta_conforme,
        ordem=qtd_atual + 1,
        ativa=True,
    )
    db.session.add(pergunta)
    db.session.commit()
    flash("Item incluído no formulário!", "success")
    return redirect(url_for("configurar_formulario", setor_aberto=setor_id))


@app.route("/formulario/perguntas/<int:pergunta_id>/editar", methods=["POST"])
@login_required
@modulo_required("acesso_formulario")
def editar_pergunta(pergunta_id):
    pergunta = Pergunta.query.get_or_404(pergunta_id)
    pergunta.categoria = request.form.get("categoria", pergunta.categoria).strip().upper()
    pergunta.texto = request.form.get("texto", pergunta.texto).strip()
    pergunta.peso = request.form.get("peso", type=int) or pergunta.peso
    pergunta.resposta_conforme = request.form.get("resposta_conforme", pergunta.resposta_conforme)
    db.session.commit()
    flash("Item atualizado com sucesso!", "success")
    return redirect(url_for("configurar_formulario", setor_aberto=pergunta.setor_id))


@app.route("/formulario/perguntas/<int:pergunta_id>/toggle", methods=["POST"])
@login_required
@modulo_required("acesso_formulario")
def toggle_pergunta(pergunta_id):
    pergunta = Pergunta.query.get_or_404(pergunta_id)
    pergunta.ativa = not pergunta.ativa
    db.session.commit()
    flash(f"Item {'ativado' if pergunta.ativa else 'desativado'}.", "info")
    return redirect(url_for("configurar_formulario", setor_aberto=pergunta.setor_id))


@app.route("/formulario/salvar-lote", methods=["POST"])
@login_required
@modulo_required("acesso_formulario")
def salvar_formulario_lote():
    setores_ativos_ids = {int(sid) for sid in request.form.getlist("setores_ativos[]")}
    perguntas_ativas_ids = {int(pid) for pid in request.form.getlist("perguntas_ativas[]")}

    for setor in Setor.query.all():
        setor.ativo = (setor.id in setores_ativos_ids)

    for pergunta in Pergunta.query.all():
        pid = pergunta.id
        categoria = request.form.get(f"categoria_{pid}")
        texto = request.form.get(f"texto_{pid}")
        peso = request.form.get(f"peso_{pid}", type=int)
        resp_conf = request.form.get(f"resposta_conforme_{pid}")

        if categoria is not None:
            pergunta.categoria = categoria.strip().upper()
        if texto is not None and texto.strip():
            pergunta.texto = texto.strip()
        if peso in (1, 2, 3):
            pergunta.peso = peso
        if resp_conf in ("SIM", "NAO"):
            pergunta.resposta_conforme = resp_conf

        pergunta.ativa = (pid in perguntas_ativas_ids)

    db.session.commit()
    flash("Todas as alterações do formulário foram salvas com sucesso!", "success")
    return redirect(url_for("configurar_formulario"))


# --- MÓDULO: RELATÓRIOS, INDICADORES E EXPORTAÇÃO ---

def _filtrar_inspecoes_usuario():
    """Helper compartilhado entre a tela de Relatórios e a Exportação Excel."""
    ids_permitidos = current_user.unidades_permitidas_ids()
    query_unidades = Unidade.query.order_by(Unidade.nome.asc())
    if ids_permitidos is not None:
        query_unidades = query_unidades.filter(Unidade.id.in_(ids_permitidos)) if ids_permitidos else query_unidades.filter(db.false())
    unidades_disp = query_unidades.all()
    ids_validos = [u.id for u in unidades_disp]

    unidade_id = request.args.get("unidade_id", type=int)
    avaliador_id = request.args.get("avaliador_id", type=int)
    data_inicio_str = request.args.get("data_inicio", "").strip()
    data_fim_str = request.args.get("data_fim", "").strip()

    hoje = date.today()
    try:
        data_inicio = datetime.strptime(data_inicio_str, "%Y-%m-%d").date() if data_inicio_str else (hoje - timedelta(days=365))
    except ValueError:
        data_inicio = hoje - timedelta(days=365)

    try:
        data_fim = datetime.strptime(data_fim_str, "%Y-%m-%d").date() if data_fim_str else hoje
    except ValueError:
        data_fim = hoje

    query_insp = Inspecao.query.filter(
        Inspecao.status == "finalizada",
        Inspecao.data_inspecao >= data_inicio,
        Inspecao.data_inspecao <= data_fim,
    )

    if ids_permitidos is not None:
        query_insp = query_insp.filter(Inspecao.unidade_id.in_(ids_validos)) if ids_validos else query_insp.filter(db.false())

    if unidade_id and unidade_id in ids_validos:
        query_insp = query_insp.filter(Inspecao.unidade_id == unidade_id)
    else:
        unidade_id = None

    if avaliador_id:
        query_insp = query_insp.filter(Inspecao.avaliador_id == avaliador_id)

    inspecoes = query_insp.order_by(Inspecao.data_inspecao.desc(), Inspecao.id.desc()).all()
    return inspecoes, unidades_disp, unidade_id, avaliador_id, data_inicio, data_fim


@app.route("/relatorios")
@login_required
@modulo_required("acesso_relatorios")
def relatorios():
    inspecoes, unidades_disp, unidade_id, avaliador_id, data_inicio, data_fim = _filtrar_inspecoes_usuario()
    avaliadores = Usuario.query.filter_by(ativo=True).order_by(Usuario.nome.asc()).all()

    total_inspecoes = len(inspecoes)
    media_geral = round(sum(i.nota_geral for i in inspecoes) / total_inspecoes, 1) if total_inspecoes else 0.0

    todas_ncs = []
    criticas_peso3 = 0
    contagem_categorias = defaultdict(int)
    dados_unidades = defaultdict(lambda: {"nome": "", "qtd": 0, "soma_nota": 0.0, "ncs": 0, "criticas": 0})

    for insp in inspecoes:
        u_stat = dados_unidades[insp.unidade_id]
        u_stat["nome"] = insp.unidade.nome
        u_stat["qtd"] += 1
        u_stat["soma_nota"] += insp.nota_geral

        for resp in insp.respostas:
            if resp.conforme is False:
                todas_ncs.append((insp, resp))
                u_stat["ncs"] += 1
                contagem_categorias[resp.pergunta.categoria] += 1
                if resp.pergunta.peso == 3:
                    criticas_peso3 += 1
                    u_stat["criticas"] += 1

    categorias_ordenadas = sorted(contagem_categorias.items(), key=lambda x: x[1], reverse=True)
    cat_labels = [c[0] for c in categorias_ordenadas]
    cat_valores = [c[1] for c in categorias_ordenadas]

    ranking_unidades = []
    for uid, st in dados_unidades.items():
        media_u = round(st["soma_nota"] / st["qtd"], 1) if st["qtd"] else 0.0
        ranking_unidades.append({
            "id": uid,
            "nome": st["nome"],
            "qtd": st["qtd"],
            "media": media_u,
            "ncs": st["ncs"],
            "criticas": st["criticas"],
        })
    ranking_unidades.sort(key=lambda x: x["media"], reverse=True)

    return render_template(
        "relatorios.html",
        inspecoes=inspecoes,
        unidades=unidades_disp,
        avaliadores=avaliadores,
        unidade_sel_id=unidade_id,
        avaliador_sel_id=avaliador_id,
        data_inicio=data_inicio.strftime("%Y-%m-%d"),
        data_fim=data_fim.strftime("%Y-%m-%d"),
        total_inspecoes=total_inspecoes,
        media_geral=media_geral,
        total_ncs=len(todas_ncs),
        criticas_peso3=criticas_peso3,
        todas_ncs=todas_ncs,
        cat_labels=cat_labels,
        cat_valores=cat_valores,
        ranking_unidades=ranking_unidades,
    )


@app.route("/relatorios/exportar-excel")
@login_required
@modulo_required("acesso_relatorios")
def exportar_relatorios_excel():
    inspecoes, _, _, _, data_inicio, data_fim = _filtrar_inspecoes_usuario()

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    ws1 = wb.active
    ws1.title = "Inspeções Realizadas"
    cabecalho1 = ["ID", "Data", "Unidade", "Avaliador", "Cargo", "Nota Geral (%)", "Qtd. Não Conformidades", "Considerações Gerais"]
    ws1.append(cabecalho1)
    for col_idx in range(1, len(cabecalho1) + 1):
        cell = ws1.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws2 = wb.create_sheet(title="Não Conformidades")
    cabecalho2 = ["ID Inspeção", "Data", "Unidade", "Setor", "Categoria", "Item / Pergunta", "Peso", "Resposta", "Descrição do Apontamento", "Qtd. Fotos"]
    ws2.append(cabecalho2)
    for col_idx in range(1, len(cabecalho2) + 1):
        cell = ws2.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for insp in inspecoes:
        ncs_insp = [r for r in insp.respostas if r.conforme is False]
        ws1.append([
            insp.id,
            insp.data_inspecao.strftime("%d/%m/%Y"),
            insp.unidade.nome,
            insp.avaliador.nome if insp.avaliador else "-",
            insp.avaliador.cargo if insp.avaliador else "-",
            round(insp.nota_geral, 1),
            len(ncs_insp),
            insp.observacoes_gerais or "",
        ])

        for nc in ncs_insp:
            ws2.append([
                insp.id,
                insp.data_inspecao.strftime("%d/%m/%Y"),
                insp.unidade.nome,
                nc.pergunta.setor.nome,
                nc.pergunta.categoria,
                nc.pergunta.texto,
                nc.pergunta.peso,
                nc.resposta,
                nc.observacao or "",
                len(nc.fotos),
            ])

    for ws in (ws1, ws2):
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 55)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    nome_arquivo = f"Relatorio_SST_{data_inicio.strftime('%Y%m%d')}_a_{data_fim.strftime('%Y%m%d')}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=nome_arquivo,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/configuracoes", methods=["GET", "POST"])
@login_required
@modulo_required("acesso_configuracoes")
def configuracoes():
    if request.method == "POST":
        acao = request.form.get("acao")

        if acao == "perfil":
            nome = request.form.get("nome", "").strip()
            if not nome:
                flash("O nome não pode ficar vazio.", "danger")
            else:
                current_user.nome = nome
                db.session.commit()
                flash("Nome atualizado com sucesso!", "success")
            return redirect(url_for("configuracoes"))

        elif acao == "senha":
            senha_atual = request.form.get("senha_atual", "")
            nova_senha = request.form.get("nova_senha", "").strip()
            confirmar_senha = request.form.get("confirmar_senha", "").strip()

            if not current_user.check_senha(senha_atual):
                flash("A senha atual informada está incorreta.", "danger")
            elif len(nova_senha) < 6:
                flash("A nova senha deve ter pelo menos 6 caracteres.", "warning")
            elif nova_senha != confirmar_senha:
                flash("A confirmação da nova senha não confere.", "warning")
            else:
                current_user.set_senha(nova_senha)
                db.session.commit()
                flash("Senha alterada com sucesso!", "success")
            return redirect(url_for("configuracoes"))

    return render_template("configuracoes.html")


# --- MÓDULO: BACKUP COMPLETO E RESTAURAÇÃO (.ZIP) ---

@app.route("/configuracoes/backup/exportar")
@login_required
@admin_required
def exportar_backup_completo():
    dados_backup = {
        "versao": "1.1",
        "gerado_em": datetime.now().isoformat(),
        "unidades": [
            {"id": u.id, "nome": u.nome, "ativa": u.ativa}
            for u in Unidade.query.order_by(Unidade.id).all()
        ],
        "equipe_gestao": [
            {"id": g.id, "unidade_id": g.unidade_id, "nome": g.nome, "email": g.email}
            for g in EquipeGestao.query.order_by(EquipeGestao.id).all()
        ],
        "usuarios": [
            {
                "id": usr.id,
                "nome": usr.nome,
                "email": usr.email,
                "senha_hash": usr.senha_hash,
                "perfil": usr.perfil,
                "cargo": usr.cargo,
                "tipo_vinculo": usr.tipo_vinculo,
                "ver_todas_unidades": usr.ver_todas_unidades,
                "pode_realizar_inspecao": usr.pode_realizar_inspecao,
                "acesso_unidades": usr.acesso_unidades,
                "acesso_formulario": usr.acesso_formulario,
                "acesso_relatorios": usr.acesso_relatorios,
                "acesso_configuracoes": usr.acesso_configuracoes,
                "ativo": usr.ativo,
                "unidades_ids": [un.id for un in usr.unidades_vinculadas],
            }
            for usr in Usuario.query.order_by(Usuario.id).all()
        ],
        "setores": [
            {"id": s.id, "nome": s.nome, "ordem": s.ordem, "ativo": s.ativo}
            for s in Setor.query.order_by(Setor.id).all()
        ],
        "perguntas": [
            {
                "id": p.id,
                "setor_id": p.setor_id,
                "categoria": p.categoria,
                "texto": p.texto,
                "peso": p.peso,
                "resposta_conforme": p.resposta_conforme,
                "ordem": p.ordem,
                "ativa": p.ativa,
            }
            for p in Pergunta.query.order_by(Pergunta.id).all()
        ],
        "unidade_setores": [
            {"id": us.id, "unidade_id": us.unidade_id, "setor_id": us.setor_id, "aplicavel": us.aplicavel}
            for us in UnidadeSetor.query.order_by(UnidadeSetor.id).all()
        ],
        "unidade_perguntas": [
            {"id": up.id, "unidade_id": up.unidade_id, "pergunta_id": up.pergunta_id, "aplicavel": up.aplicavel}
            for up in UnidadePergunta.query.order_by(UnidadePergunta.id).all()
        ],
        "inspecoes": [
            {
                "id": i.id,
                "unidade_id": i.unidade_id,
                "avaliador_id": i.avaliador_id,
                "data_inspecao": i.data_inspecao.isoformat(),
                "nota_geral": i.nota_geral,
                "observacoes_gerais": i.observacoes_gerais,
                "status": i.status,
            }
            for i in Inspecao.query.order_by(Inspecao.id).all()
        ],
        "respostas_inspecao": [
            {
                "id": r.id,
                "inspecao_id": r.inspecao_id,
                "pergunta_id": r.pergunta_id,
                "resposta": r.resposta,
                "conforme": r.conforme,
                "pontos_perdidos": r.pontos_perdidos,
                "observacao": r.observacao,
            }
            for r in RespostaInspecao.query.order_by(RespostaInspecao.id).all()
        ],
        "comentarios_setor": [
            {
                "id": c.id,
                "inspecao_id": c.inspecao_id,
                "setor_id": c.setor_id,
                "nota_setor": c.nota_setor,
                "comentario": c.comentario,
            }
            for c in ComentarioSetor.query.order_by(ComentarioSetor.id).all()
        ],
        "fotos_apontamento": [
            {"id": f.id, "resposta_id": f.resposta_id, "caminho_arquivo": f.caminho_arquivo}
            for f in FotoApontamento.query.order_by(FotoApontamento.id).all()
        ],
    }

    buffer_zip = io.BytesIO()
    with zipfile.ZipFile(buffer_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("backup.json", json.dumps(dados_backup, ensure_ascii=False, indent=2))

        pasta_uploads = os.path.join(app.root_path, "static", "uploads", "inspecoes")
        if os.path.exists(pasta_uploads):
            for nome_arq in os.listdir(pasta_uploads):
                caminho_full = os.path.join(pasta_uploads, nome_arq)
                if os.path.isfile(caminho_full):
                    zf.write(caminho_full, arcname=f"uploads/inspecoes/{nome_arq}")

    buffer_zip.seek(0)
    nome_zip = f"Backup_Inspecao_SST_{datetime.now().strftime('%Y%m%d_%H%M')}.zip"
    return send_file(
        buffer_zip,
        as_attachment=True,
        download_name=nome_zip,
        mimetype="application/zip",
    )


@app.route("/configuracoes/backup/restaurar", methods=["POST"])
@login_required
@admin_required
def restaurar_backup_completo():
    arquivo = request.files.get("arquivo_backup")
    if not arquivo or not arquivo.filename.lower().endswith(".zip"):
        flash("Selecione um arquivo de backup válido no formato .zip.", "danger")
        return redirect(url_for("configuracoes"))

    try:
        with zipfile.ZipFile(arquivo, "r") as zf:
            if "backup.json" not in zf.namelist():
                flash("Arquivo .zip inválido: 'backup.json' não encontrado.", "danger")
                return redirect(url_for("configuracoes"))

            dados = json.loads(zf.read("backup.json").decode("utf-8"))

            FotoApontamento.query.delete()
            ComentarioSetor.query.delete()
            RespostaInspecao.query.delete()
            Inspecao.query.delete()
            UnidadePergunta.query.delete()
            UnidadeSetor.query.delete()
            Pergunta.query.delete()
            Setor.query.delete()
            EquipeGestao.query.delete()

            for u_atual in Usuario.query.all():
                u_atual.unidades_vinculadas = []
            db.session.flush()

            Usuario.query.delete()
            Unidade.query.delete()
            db.session.flush()

            mapa_unidades = {}
            for u in dados.get("unidades", []):
                obj_u = Unidade(id=u["id"], nome=u["nome"], ativa=u["ativa"])
                db.session.add(obj_u)
                mapa_unidades[u["id"]] = obj_u
            db.session.flush()

            for g in dados.get("equipe_gestao", []):
                db.session.add(EquipeGestao(id=g["id"], unidade_id=g["unidade_id"], nome=g["nome"], email=g["email"]))

            for usr in dados.get("usuarios", []):
                obj_usr = Usuario(
                    id=usr["id"],
                    nome=usr["nome"],
                    email=usr["email"],
                    senha_hash=usr["senha_hash"],
                    perfil=usr["perfil"],
                    cargo=usr["cargo"],
                    tipo_vinculo=usr.get("tipo_vinculo", "responsavel"),
                    ver_todas_unidades=usr.get("ver_todas_unidades", False),
                    pode_realizar_inspecao=usr.get("pode_realizar_inspecao", True),
                    acesso_unidades=usr.get("acesso_unidades", True),
                    acesso_formulario=usr.get("acesso_formulario", False),
                    acesso_relatorios=usr.get("acesso_relatorios", True),
                    acesso_configuracoes=usr.get("acesso_configuracoes", True),
                    ativo=usr.get("ativo", True),
                )
                obj_usr.unidades_vinculadas = [
                    mapa_unidades[uid] for uid in usr.get("unidades_ids", []) if uid in mapa_unidades
                ]
                db.session.add(obj_usr)
            db.session.flush()

            for s in dados.get("setores", []):
                db.session.add(Setor(id=s["id"], nome=s["nome"], ordem=s["ordem"], ativo=s["ativo"]))
            db.session.flush()

            for p in dados.get("perguntas", []):
                db.session.add(
                    Pergunta(
                        id=p["id"],
                        setor_id=p["setor_id"],
                        categoria=p["categoria"],
                        texto=p["texto"],
                        peso=p["peso"],
                        resposta_conforme=p["resposta_conforme"],
                        ordem=p["ordem"],
                        ativa=p["ativa"],
                    )
                )
            db.session.flush()

            for us in dados.get("unidade_setores", []):
                db.session.add(
                    UnidadeSetor(id=us["id"], unidade_id=us["unidade_id"], setor_id=us["setor_id"], aplicavel=us["aplicavel"])
                )

            for up in dados.get("unidade_perguntas", []):
                db.session.add(
                    UnidadePergunta(
                        id=up["id"], unidade_id=up["unidade_id"], pergunta_id=up["pergunta_id"], aplicavel=up["aplicavel"]
                    )
                )
            db.session.flush()

            for i in dados.get("inspecoes", []):
                db.session.add(
                    Inspecao(
                        id=i["id"],
                        unidade_id=i["unidade_id"],
                        avaliador_id=i["avaliador_id"],
                        data_inspecao=date.fromisoformat(i["data_inspecao"]),
                        nota_geral=i["nota_geral"],
                        observacoes_gerais=i.get("observacoes_gerais"),
                        status=i.get("status", "finalizada"),
                    )
                )
            db.session.flush()

            for r in dados.get("respostas_inspecao", []):
                db.session.add(
                    RespostaInspecao(
                        id=r["id"],
                        inspecao_id=r["inspecao_id"],
                        pergunta_id=r["pergunta_id"],
                        resposta=r["resposta"],
                        conforme=r["conforme"],
                        pontos_perdidos=r["pontos_perdidos"],
                        observacao=r.get("observacao"),
                    )
                )
            db.session.flush()

            for c in dados.get("comentarios_setor", []):
                db.session.add(
                    ComentarioSetor(
                        id=c["id"],
                        inspecao_id=c["inspecao_id"],
                        setor_id=c["setor_id"],
                        nota_setor=c["nota_setor"],
                        comentario=c.get("comentario"),
                    )
                )

            for f in dados.get("fotos_apontamento", []):
                db.session.add(
                    FotoApontamento(id=f["id"], resposta_id=f["resposta_id"], caminho_arquivo=f["caminho_arquivo"])
                )

            db.session.commit()

            tabelas_seq = [
                "unidades", "equipe_gestao", "usuarios", "setores", "perguntas",
                "unidade_setores", "unidade_perguntas", "inspecoes",
                "respostas_inspecao", "comentarios_setor", "fotos_apontamento"
            ]
            for tbl in tabelas_seq:
                db.session.execute(
                    db.text(f"SELECT setval(pg_get_serial_sequence('{tbl}', 'id'), COALESCE((SELECT MAX(id) FROM {tbl}), 1), true);")
                )
            db.session.commit()

            pasta_static = os.path.join(app.root_path, "static")
            os.makedirs(os.path.join(pasta_static, "uploads", "inspecoes"), exist_ok=True)
            for item_zip in zf.namelist():
                if item_zip.startswith("uploads/inspecoes/") and not item_zip.endswith("/"):
                    destino_arq = os.path.join(pasta_static, item_zip)
                    with open(destino_arq, "wb") as f_out:
                        f_out.write(zf.read(item_zip))

        flash("Backup restaurado com sucesso! Todos os dados e fotos foram recuperados.", "success")
    except Exception as exc:
        db.session.rollback()
        flash(f"Erro ao restaurar backup: {str(exc)}", "danger")

    return redirect(url_for("configuracoes"))


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)