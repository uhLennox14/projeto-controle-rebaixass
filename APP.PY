from flask import (
    Flask, render_template, request, redirect, send_from_directory,
    send_file, session, url_for, flash
)
import sqlite3
import os
import re
import uuid
import shutil
from io import BytesIO
from functools import wraps
from datetime import datetime
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT
from reportlab.lib.units import cm, mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
from reportlab.lib.utils import ImageReader

app = Flask(__name__)
app.secret_key = "TROQUE_AQUI_POR_UMA_CHAVE_FORTE_E_SECRETA"

UPLOAD_FOLDER = "uploads"
BACKUP_FOLDER = "backups"

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["BACKUP_FOLDER"] = BACKUP_FOLDER

if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

if not os.path.exists(BACKUP_FOLDER):
    os.makedirs(BACKUP_FOLDER)


def conectar():
    return sqlite3.connect("banco.db")


def obter_usuario_por_id(usuario_id):
    conn = conectar()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT id, nome, usuario, perfil, ativo
        FROM usuarios
        WHERE id = ?
    """, (usuario_id,))
    usuario = cursor.fetchone()
    conn.close()
    return usuario


def usuario_logado():
    usuario_id = session.get("usuario_id")
    if not usuario_id:
        return None
    return obter_usuario_por_id(usuario_id)


@app.context_processor
def inject_user():
    return {
        "usuario_logado": usuario_logado()
    }


def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if "usuario_id" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated_function


def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        usuario = usuario_logado()
        if not usuario:
            return redirect(url_for("login"))

        if usuario[3] != "admin":
            flash("Acesso restrito ao administrador.", "erro")
            return redirect(url_for("home"))

        return f(*args, **kwargs)
    return decorated_function


def registrar_log(acao, entidade, referencia_id, descricao=""):
    usuario = usuario_logado()
    usuario_id = usuario[0] if usuario else None
    usuario_nome = usuario[1] if usuario else "Sistema"

    conn = conectar()
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO auditoria_logs (usuario_id, usuario_nome, acao, entidade, referencia_id, descricao)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (usuario_id, usuario_nome, acao, entidade, referencia_id, descricao))
    conn.commit()
    conn.close()


def normalizar_mes(valor):
    if not valor:
        return ""

    valor = valor.strip()

    if re.fullmatch(r"\d{4}-\d{2}", valor):
        return valor

    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", valor):
        return valor[:7]

    return ""


def interpretar_data(texto):
    if not texto:
        return ""

    texto = texto.strip().lower()

    meses = {
        "jan": "01", "janeiro": "01",
        "fev": "02", "fevereiro": "02",
        "mar": "03", "marco": "03", "março": "03",
        "abr": "04", "abril": "04",
        "mai": "05", "maio": "05",
        "jun": "06", "junho": "06",
        "jul": "07", "julho": "07",
        "ago": "08", "agosto": "08",
        "set": "09", "setembro": "09",
        "out": "10", "outubro": "10",
        "nov": "11", "novembro": "11",
        "dez": "12", "dezembro": "12"
    }

    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", texto):
        return texto

    if re.fullmatch(r"\d{4}-\d{2}", texto):
        return texto

    if re.fullmatch(r"\d{2}/\d{2}/\d{4}", texto):
        dia, mes, ano = texto.split("/")
        return f"{ano}-{mes}-{dia}"

    if re.fullmatch(r"\d{2}/\d{4}", texto):
        mes, ano = texto.split("/")
        return f"{ano}-{mes}"

    if re.fullmatch(r"[a-zç]+/\d{4}", texto):
        mes_txt, ano = texto.split("/")
        if mes_txt in meses:
            return f"{ano}-{meses[mes_txt]}"

    if re.fullmatch(r"[a-zç]+\s+\d{4}", texto):
        partes = texto.split()
        if len(partes) == 2:
            mes_txt, ano = partes
            if mes_txt in meses:
                return f"{ano}-{meses[mes_txt]}"

    return ""


def validar_data_lancamento(data_iso):
    if not data_iso:
        return False, "Data inválida."

    try:
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", data_iso):
            ano = int(data_iso[:4])
            mes = int(data_iso[5:7])
            dia = int(data_iso[8:10])
            datetime(ano, mes, dia)
        elif re.fullmatch(r"\d{4}-\d{2}", data_iso):
            ano = int(data_iso[:4])
            mes = int(data_iso[5:7])
            if mes < 1 or mes > 12:
                return False, "Mês inválido."
        else:
            return False, "Formato de data inválido."
    except Exception:
        return False, "Data inválida."

    if ano < 2000 or ano > 2100:
        return False, "Ano fora da faixa permitida."

    return True, ""


def formatar_data_br(valor):
    if not valor:
        return ""

    valor = valor.strip()

    meses = {
        "01": "Jan", "02": "Fev", "03": "Mar", "04": "Abr",
        "05": "Mai", "06": "Jun", "07": "Jul", "08": "Ago",
        "09": "Set", "10": "Out", "11": "Nov", "12": "Dez"
    }

    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", valor):
        return f"{valor[8:10]}/{valor[5:7]}/{valor[:4]}"

    if re.fullmatch(r"\d{4}-\d{2}", valor):
        return f"{meses.get(valor[5:7], valor[5:7])}/{valor[:4]}"

    return valor


def formatar_data_input(valor):
    if not valor:
        return ""

    valor = valor.strip()

    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", valor):
        return f"{valor[8:10]}/{valor[5:7]}/{valor[:4]}"

    if re.fullmatch(r"\d{4}-\d{2}", valor):
        return f"{valor[5:7]}/{valor[:4]}"

    return valor


app.jinja_env.filters["data_br"] = formatar_data_br
app.jinja_env.filters["data_input"] = formatar_data_input


def criar_banco():
    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS fornecedores (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        codigo TEXT,
        serie TEXT,
        nome TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS debitos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        fornecedor_id INTEGER,
        usuario_id INTEGER,
        tipo TEXT,
        data TEXT,
        valor REAL,
        arquivo TEXT,
        arquivo_original TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS pagamentos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        fornecedor_id INTEGER,
        usuario_id INTEGER,
        tipo TEXT,
        data TEXT,
        valor REAL,
        arquivo TEXT,
        arquivo_original TEXT
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS usuarios (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nome TEXT NOT NULL,
        usuario TEXT NOT NULL UNIQUE,
        senha_hash TEXT NOT NULL,
        perfil TEXT NOT NULL CHECK (perfil IN ('admin', 'normal')),
        ativo INTEGER NOT NULL DEFAULT 1,
        criado_em TEXT DEFAULT CURRENT_TIMESTAMP
    )
    """)

    cursor.execute("""
    CREATE TABLE IF NOT EXISTS auditoria_logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        usuario_id INTEGER,
        usuario_nome TEXT,
        acao TEXT NOT NULL,
        entidade TEXT NOT NULL,
        referencia_id INTEGER,
        descricao TEXT,
        criado_em TEXT DEFAULT CURRENT_TIMESTAMP
    )
    """)

    cursor.execute("PRAGMA table_info(fornecedores)")
    colunas_fornecedores = [col[1] for col in cursor.fetchall()]
    if "codigo" not in colunas_fornecedores:
        cursor.execute("ALTER TABLE fornecedores ADD COLUMN codigo TEXT")
    if "serie" not in colunas_fornecedores:
        cursor.execute("ALTER TABLE fornecedores ADD COLUMN serie TEXT")

    cursor.execute("PRAGMA table_info(debitos)")
    colunas_debitos = [col[1] for col in cursor.fetchall()]
    if "usuario_id" not in colunas_debitos:
        cursor.execute("ALTER TABLE debitos ADD COLUMN usuario_id INTEGER")
    if "arquivo_original" not in colunas_debitos:
        cursor.execute("ALTER TABLE debitos ADD COLUMN arquivo_original TEXT")

    cursor.execute("PRAGMA table_info(pagamentos)")
    colunas_pagamentos = [col[1] for col in cursor.fetchall()]
    if "usuario_id" not in colunas_pagamentos:
        cursor.execute("ALTER TABLE pagamentos ADD COLUMN usuario_id INTEGER")
    if "arquivo_original" not in colunas_pagamentos:
        cursor.execute("ALTER TABLE pagamentos ADD COLUMN arquivo_original TEXT")

    cursor.execute("SELECT COUNT(*) FROM usuarios")
    total_usuarios = cursor.fetchone()[0]

    if total_usuarios == 0:
        cursor.execute("""
            INSERT INTO usuarios (nome, usuario, senha_hash, perfil, ativo)
            VALUES (?, ?, ?, ?, ?)
        """, (
            "Administrador",
            "admin",
            generate_password_hash("admin123"),
            "admin",
            1
        ))

    conn.commit()
    conn.close()


criar_banco()


def clausula_order_by_data(alias=""):
    prefixo = f"{alias}." if alias else ""
    return f"""
        ORDER BY
            CASE
                WHEN LENGTH({prefixo}data) = 7 THEN {prefixo}data || '-01'
                ELSE {prefixo}data
            END ASC,
            {prefixo}id ASC
    """


def salvar_arquivo_upload(arquivo):
    if not arquivo or arquivo.filename == "":
        return "", ""

    nome_original = secure_filename(arquivo.filename)
    extensao = os.path.splitext(nome_original)[1]
    nome_unico = f"{uuid.uuid4().hex}{extensao}"
    caminho = os.path.join(app.config["UPLOAD_FOLDER"], nome_unico)
    arquivo.save(caminho)
    return nome_unico, nome_original


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("usuario_id"):
        return redirect(url_for("home"))

    if request.method == "POST":
        usuario_digitado = request.form.get("usuario", "").strip()
        senha_digitada = request.form.get("senha", "")

        conn = conectar()
        cursor = conn.cursor()
        cursor.execute("""
            SELECT id, nome, usuario, senha_hash, perfil, ativo
            FROM usuarios
            WHERE usuario = ?
        """, (usuario_digitado,))
        usuario = cursor.fetchone()
        conn.close()

        if not usuario:
            flash("Usuário ou senha inválidos.", "erro")
            return render_template("login.html")

        if usuario[5] != 1:
            flash("Esta conta está desativada.", "erro")
            return render_template("login.html")

        if not check_password_hash(usuario[3], senha_digitada):
            flash("Usuário ou senha inválidos.", "erro")
            return render_template("login.html")

        session["usuario_id"] = usuario[0]
        session["usuario_nome"] = usuario[1]
        session["usuario_perfil"] = usuario[4]

        return redirect(url_for("home"))

    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route('/uploads/<filename>')
@login_required
def uploaded_file(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)


# ---------------- AUDITORIA ----------------
@app.route("/auditoria")
@admin_required
def auditoria():
    conn = conectar()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT id, usuario_nome, acao, entidade, referencia_id, descricao, criado_em
        FROM auditoria_logs
        ORDER BY id DESC
        LIMIT 300
    """)
    logs = cursor.fetchall()
    conn.close()
    return render_template("auditoria.html", logs=logs)


# ---------------- BACKUP ----------------
@app.route("/backup")
@admin_required
def backup_banco():
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    nome_arquivo = f"backup_banco_{timestamp}.db"
    caminho_backup = os.path.join(app.config["BACKUP_FOLDER"], nome_arquivo)

    shutil.copy("banco.db", caminho_backup)
    registrar_log("BACKUP", "banco", 0, f"Backup gerado: {nome_arquivo}")

    return send_file(caminho_backup, as_attachment=True, download_name=nome_arquivo)


# ---------------- EXCEL FORNECEDOR ----------------
@app.route("/exportar_excel_fornecedor/<int:id>")
@login_required
def exportar_excel_fornecedor(id):
    mes = normalizar_mes(request.args.get("mes"))

    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("SELECT id, codigo, serie, nome FROM fornecedores WHERE id=?", (id,))
    fornecedor = cursor.fetchone()

    if not fornecedor:
        conn.close()
        return "Fornecedor não encontrado", 404

    order_clause_debitos = clausula_order_by_data("d")
    order_clause_pagamentos = clausula_order_by_data("p")

    base_select_debitos = """
        SELECT
            d.tipo,
            d.data,
            d.valor,
            d.arquivo_original,
            COALESCE(u.nome, '-') AS usuario_nome
        FROM debitos d
        LEFT JOIN usuarios u ON u.id = d.usuario_id
    """

    base_select_pagamentos = """
        SELECT
            p.tipo,
            p.data,
            p.valor,
            p.arquivo_original,
            COALESCE(u.nome, '-') AS usuario_nome
        FROM pagamentos p
        LEFT JOIN usuarios u ON u.id = p.usuario_id
    """

    if mes:
        cursor.execute(f"""
            {base_select_debitos}
            WHERE d.fornecedor_id=? AND substr(d.data,1,7)=?
            {order_clause_debitos}
        """, (id, mes))
        debitos = cursor.fetchall()

        cursor.execute(f"""
            {base_select_pagamentos}
            WHERE p.fornecedor_id=? AND substr(p.data,1,7)=?
            {order_clause_pagamentos}
        """, (id, mes))
        pagamentos = cursor.fetchall()
    else:
        cursor.execute(f"""
            {base_select_debitos}
            WHERE d.fornecedor_id=?
            {order_clause_debitos}
        """, (id,))
        debitos = cursor.fetchall()

        cursor.execute(f"""
            {base_select_pagamentos}
            WHERE p.fornecedor_id=?
            {order_clause_pagamentos}
        """, (id,))
        pagamentos = cursor.fetchall()

    conn.close()

    wb = Workbook()

    ws_resumo = wb.active
    ws_resumo.title = "Resumo"

    ws_resumo.append(["Fornecedor", fornecedor[3]])
    ws_resumo.append(["Código", fornecedor[1] or ""])
    ws_resumo.append(["Série", fornecedor[2] or ""])
    ws_resumo.append(["Período", formatar_data_br(mes) if mes else "Geral"])
    ws_resumo.append([])

    total_debitos = sum(d[2] for d in debitos)
    total_pagamentos = sum(p[2] for p in pagamentos)
    saldo = total_pagamentos - total_debitos

    ws_resumo.append(["Total Débitos", total_debitos])
    ws_resumo.append(["Total Pagamentos", total_pagamentos])
    ws_resumo.append(["Saldo", saldo])

    ws_debitos = wb.create_sheet("Rebaixas")
    ws_debitos.append(["Tipo", "Data", "Valor", "Arquivo", "Usuário"])
    for d in debitos:
        ws_debitos.append([
            d[0],
            formatar_data_br(d[1]),
            d[2],
            d[3] or "",
            d[4]
        ])

    ws_pagamentos = wb.create_sheet("Pagamentos")
    ws_pagamentos.append(["Tipo", "Data", "Valor", "Arquivo", "Usuário"])
    for p in pagamentos:
        ws_pagamentos.append([
            p[0],
            formatar_data_br(p[1]),
            p[2],
            p[3] or "",
            p[4]
        ])

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    registrar_log("EXPORTAR", "excel_fornecedor", id, f"Excel exportado do fornecedor {fornecedor[3]}")

    nome_arquivo = f"fornecedor_{fornecedor[3].replace(' ', '_')}"
    if mes:
        nome_arquivo += f"_{mes}"
    nome_arquivo += ".xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=nome_arquivo,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ---------------- USUÁRIOS ----------------
@app.route("/usuarios")
@admin_required
def usuarios():
    conn = conectar()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT id, nome, usuario, perfil, ativo, criado_em
        FROM usuarios
        ORDER BY nome ASC
    """)
    lista_usuarios = cursor.fetchall()
    conn.close()
    return render_template("usuarios.html", usuarios=lista_usuarios)


@app.route("/usuarios/adicionar", methods=["POST"])
@admin_required
def adicionar_usuario():
    nome = request.form.get("nome", "").strip()
    usuario = request.form.get("usuario", "").strip()
    senha = request.form.get("senha", "").strip()
    perfil = request.form.get("perfil", "").strip()

    if not nome or not usuario or not senha or perfil not in ("admin", "normal"):
        flash("Preencha todos os campos corretamente.", "erro")
        return redirect(url_for("usuarios"))

    conn = conectar()
    cursor = conn.cursor()

    try:
        cursor.execute("""
            INSERT INTO usuarios (nome, usuario, senha_hash, perfil, ativo)
            VALUES (?, ?, ?, ?, 1)
        """, (nome, usuario, generate_password_hash(senha), perfil))
        conn.commit()
        flash("Usuário criado com sucesso.", "ok")
        registrar_log("CRIAR", "usuario", cursor.lastrowid, f"Usuário criado: {usuario}")
    except sqlite3.IntegrityError:
        flash("Já existe um usuário com esse login.", "erro")

    conn.close()
    return redirect(url_for("usuarios"))


@app.route("/usuarios/toggle/<int:id>", methods=["POST"])
@admin_required
def toggle_usuario(id):
    usuario_atual = usuario_logado()

    if usuario_atual and usuario_atual[0] == id:
        flash("Você não pode desativar sua própria conta.", "erro")
        return redirect(url_for("usuarios"))

    conn = conectar()
    cursor = conn.cursor()
    cursor.execute("SELECT ativo, usuario FROM usuarios WHERE id = ?", (id,))
    registro = cursor.fetchone()

    if not registro:
        conn.close()
        flash("Usuário não encontrado.", "erro")
        return redirect(url_for("usuarios"))

    novo_status = 0 if registro[0] == 1 else 1
    cursor.execute("UPDATE usuarios SET ativo = ? WHERE id = ?", (novo_status, id))
    conn.commit()
    conn.close()

    registrar_log("ATUALIZAR", "usuario", id, f"Status alterado para {novo_status} do usuário {registro[1]}")
    flash("Status do usuário atualizado.", "ok")
    return redirect(url_for("usuarios"))


@app.route("/usuarios/redefinir_senha/<int:id>", methods=["POST"])
@admin_required
def redefinir_senha_usuario(id):
    nova_senha = request.form.get("nova_senha", "").strip()

    if not nova_senha:
        flash("Informe uma nova senha.", "erro")
        return redirect(url_for("usuarios"))

    conn = conectar()
    cursor = conn.cursor()
    cursor.execute("""
        UPDATE usuarios
        SET senha_hash = ?
        WHERE id = ?
    """, (generate_password_hash(nova_senha), id))
    conn.commit()
    conn.close()

    registrar_log("ATUALIZAR", "usuario", id, "Senha redefinida")
    flash("Senha redefinida com sucesso.", "ok")
    return redirect(url_for("usuarios"))


@app.route("/usuarios/excluir/<int:id>", methods=["POST"])
@admin_required
def excluir_usuario(id):
    usuario_atual = usuario_logado()

    if usuario_atual and usuario_atual[0] == id:
        flash("Você não pode excluir sua própria conta.", "erro")
        return redirect(url_for("usuarios"))

    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("SELECT perfil, usuario FROM usuarios WHERE id = ?", (id,))
    usuario = cursor.fetchone()

    if not usuario:
        conn.close()
        flash("Usuário não encontrado.", "erro")
        return redirect(url_for("usuarios"))

    if usuario[0] == "admin":
        cursor.execute("SELECT COUNT(*) FROM usuarios WHERE perfil = 'admin' AND ativo = 1")
        total_admins = cursor.fetchone()[0]
        if total_admins <= 1:
            conn.close()
            flash("Não é permitido excluir o último administrador ativo.", "erro")
            return redirect(url_for("usuarios"))

    cursor.execute("DELETE FROM usuarios WHERE id = ?", (id,))
    conn.commit()
    conn.close()

    registrar_log("EXCLUIR", "usuario", id, f"Usuário excluído: {usuario[1]}")
    flash("Usuário excluído com sucesso.", "ok")
    return redirect(url_for("usuarios"))


# ---------------- DASHBOARD ----------------
@app.route("/dashboard")
@login_required
def dashboard():
    mes = normalizar_mes(request.args.get("mes"))

    conn = conectar()
    cursor = conn.cursor()

    if mes:
        cursor.execute("SELECT SUM(valor) FROM debitos WHERE substr(data,1,7)=?", (mes,))
        total_debitos = cursor.fetchone()[0] or 0

        cursor.execute("SELECT SUM(valor) FROM pagamentos WHERE substr(data,1,7)=?", (mes,))
        total_pagamentos = cursor.fetchone()[0] or 0
    else:
        cursor.execute("SELECT SUM(valor) FROM debitos")
        total_debitos = cursor.fetchone()[0] or 0

        cursor.execute("SELECT SUM(valor) FROM pagamentos")
        total_pagamentos = cursor.fetchone()[0] or 0

    saldo = total_pagamentos - total_debitos

    cursor.execute("SELECT id, codigo, serie, nome FROM fornecedores ORDER BY LOWER(nome) ASC")
    fornecedores = cursor.fetchall()

    ranking = []

    for fornecedor in fornecedores:
        fid, codigo, serie, nome = fornecedor

        if mes:
            cursor.execute("""
                SELECT SUM(valor)
                FROM debitos
                WHERE fornecedor_id=? AND substr(data,1,7)=?
            """, (fid, mes))
            deb = cursor.fetchone()[0] or 0

            cursor.execute("""
                SELECT SUM(valor)
                FROM pagamentos
                WHERE fornecedor_id=? AND substr(data,1,7)=?
            """, (fid, mes))
            pag = cursor.fetchone()[0] or 0
        else:
            cursor.execute("SELECT SUM(valor) FROM debitos WHERE fornecedor_id=?", (fid,))
            deb = cursor.fetchone()[0] or 0

            cursor.execute("SELECT SUM(valor) FROM pagamentos WHERE fornecedor_id=?", (fid,))
            pag = cursor.fetchone()[0] or 0

        saldo_fornecedor = pag - deb

        ranking.append({
            "id": fid,
            "codigo": codigo or "",
            "serie": serie or "",
            "nome": nome,
            "saldo": saldo_fornecedor
        })

    ranking_negativos = sorted(ranking, key=lambda x: x["saldo"])[:5]
    ranking_positivos = sorted(ranking, key=lambda x: x["saldo"], reverse=True)[:5]

    cursor.execute("""
        SELECT substr(data,1,7) AS mes, SUM(valor)
        FROM debitos
        WHERE data IS NOT NULL AND data != ''
        GROUP BY substr(data,1,7)
        ORDER BY mes
    """)
    debitos_por_mes = {linha[0]: linha[1] or 0 for linha in cursor.fetchall() if linha[0]}

    cursor.execute("""
        SELECT substr(data,1,7) AS mes, SUM(valor)
        FROM pagamentos
        WHERE data IS NOT NULL AND data != ''
        GROUP BY substr(data,1,7)
        ORDER BY mes
    """)
    pagamentos_por_mes = {linha[0]: linha[1] or 0 for linha in cursor.fetchall() if linha[0]}

    meses_ordenados = sorted(set(debitos_por_mes.keys()) | set(pagamentos_por_mes.keys()))

    nomes_meses = {
        "01": "Jan", "02": "Fev", "03": "Mar", "04": "Abr",
        "05": "Mai", "06": "Jun", "07": "Jul", "08": "Ago",
        "09": "Set", "10": "Out", "11": "Nov", "12": "Dez"
    }

    labels_evolucao = []
    saldos_evolucao = []

    for mes_ref in meses_ordenados:
        ano = mes_ref[:4]
        num_mes = mes_ref[5:7]
        label = f"{nomes_meses.get(num_mes, num_mes)}/{ano[2:]}"
        saldo_mes = (pagamentos_por_mes.get(mes_ref, 0) or 0) - (debitos_por_mes.get(mes_ref, 0) or 0)

        labels_evolucao.append(label)
        saldos_evolucao.append(round(saldo_mes, 2))

    conn.close()

    return render_template(
        "dashboard.html",
        total_debitos=total_debitos,
        total_pagamentos=total_pagamentos,
        saldo=saldo,
        mes=mes,
        ranking_negativos=ranking_negativos,
        ranking_positivos=ranking_positivos,
        labels_evolucao=labels_evolucao,
        saldos_evolucao=saldos_evolucao
    )


# ---------------- HOME ----------------
@app.route("/")
@login_required
def home():
    conn = conectar()
    cursor = conn.cursor()

    fornecedores = []

    cursor.execute("SELECT id, codigo, serie, nome FROM fornecedores ORDER BY LOWER(nome) ASC")
    lista = cursor.fetchall()

    total_fornecedores = 0
    total_negativos = 0
    total_positivos = 0
    saldo_geral = 0

    for f in lista:
        fornecedor_id = f[0]
        codigo = f[1] or ""
        serie = f[2] or ""
        nome = f[3]

        cursor.execute("SELECT SUM(valor) FROM debitos WHERE fornecedor_id=?", (fornecedor_id,))
        total_debitos = cursor.fetchone()[0] or 0

        cursor.execute("SELECT SUM(valor) FROM pagamentos WHERE fornecedor_id=?", (fornecedor_id,))
        total_pagamentos = cursor.fetchone()[0] or 0

        saldo_fornecedor = total_pagamentos - total_debitos
        saldo_geral += saldo_fornecedor
        total_fornecedores += 1

        if saldo_fornecedor < 0:
            total_negativos += 1
        elif saldo_fornecedor > 0:
            total_positivos += 1

        fornecedores.append({
            "id": fornecedor_id,
            "codigo": codigo,
            "serie": serie,
            "nome": nome,
            "saldo": saldo_fornecedor
        })

    conn.close()
    return render_template(
        "index.html",
        fornecedores=fornecedores,
        total_fornecedores=total_fornecedores,
        total_negativos=total_negativos,
        total_positivos=total_positivos,
        saldo_geral=saldo_geral
    )


# ---------------- FORNECEDOR ----------------
@app.route("/fornecedor/<int:id>")
@login_required
def fornecedor(id):
    mes = normalizar_mes(request.args.get("mes"))

    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("SELECT id, codigo, serie, nome FROM fornecedores WHERE id=?", (id,))
    fornecedor = cursor.fetchone()

    if not fornecedor:
        conn.close()
        return "Fornecedor não encontrado", 404

    order_clause_debitos = clausula_order_by_data("d")
    order_clause_pagamentos = clausula_order_by_data("p")

    base_select = """
        SELECT
            d.id,
            d.tipo,
            d.data,
            d.valor,
            d.arquivo,
            d.arquivo_original,
            COALESCE(u.nome, '-') AS usuario_nome
        FROM debitos d
        LEFT JOIN usuarios u ON u.id = d.usuario_id
    """

    base_select_pag = """
        SELECT
            p.id,
            p.tipo,
            p.data,
            p.valor,
            p.arquivo,
            p.arquivo_original,
            COALESCE(u.nome, '-') AS usuario_nome
        FROM pagamentos p
        LEFT JOIN usuarios u ON u.id = p.usuario_id
    """

    if mes:
        cursor.execute(f"""
            {base_select}
            WHERE d.fornecedor_id=? AND substr(d.data,1,7)=?
            {order_clause_debitos}
        """, (id, mes))
        debitos = cursor.fetchall()

        cursor.execute(f"""
            {base_select_pag}
            WHERE p.fornecedor_id=? AND substr(p.data,1,7)=?
            {order_clause_pagamentos}
        """, (id, mes))
        pagamentos = cursor.fetchall()
    else:
        cursor.execute(f"""
            {base_select}
            WHERE d.fornecedor_id=?
            {order_clause_debitos}
        """, (id,))
        debitos = cursor.fetchall()

        cursor.execute(f"""
            {base_select_pag}
            WHERE p.fornecedor_id=?
            {order_clause_pagamentos}
        """, (id,))
        pagamentos = cursor.fetchall()

    total_debitos = sum(d[3] for d in debitos)
    total_pagamentos = sum(p[3] for p in pagamentos)
    saldo = total_pagamentos - total_debitos

    conn.close()

    return render_template(
        "fornecedor.html",
        fornecedor=fornecedor,
        debitos=debitos,
        pagamentos=pagamentos,
        saldo=saldo,
        mes=mes
    )


# ---------------- PDF DO FORNECEDOR ----------------
@app.route("/gerar_pdf_fornecedor/<int:id>")
@login_required
def gerar_pdf_fornecedor(id):
    mes = normalizar_mes(request.args.get("mes"))

    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("SELECT id, codigo, serie, nome FROM fornecedores WHERE id=?", (id,))
    fornecedor = cursor.fetchone()

    if not fornecedor:
        conn.close()
        return "Fornecedor não encontrado", 404

    order_clause = clausula_order_by_data()

    if mes:
        cursor.execute(f"""
            SELECT tipo, data, valor
            FROM debitos
            WHERE fornecedor_id=? AND substr(data,1,7)=?
            {order_clause}
        """, (id, mes))
        debitos = cursor.fetchall()

        cursor.execute(f"""
            SELECT tipo, data, valor
            FROM pagamentos
            WHERE fornecedor_id=? AND substr(data,1,7)=?
            {order_clause}
        """, (id, mes))
        pagamentos = cursor.fetchall()
    else:
        cursor.execute(f"""
            SELECT tipo, data, valor
            FROM debitos
            WHERE fornecedor_id=?
            {order_clause}
        """, (id,))
        debitos = cursor.fetchall()

        cursor.execute(f"""
            SELECT tipo, data, valor
            FROM pagamentos
            WHERE fornecedor_id=?
            {order_clause}
        """, (id,))
        pagamentos = cursor.fetchall()

    conn.close()

    total_debitos = sum(d[2] for d in debitos)
    total_pagamentos = sum(p[2] for p in pagamentos)
    saldo = total_pagamentos - total_debitos

    def dinheiro(valor):
        return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def caminho_logo_manaira():
        """
        Procura a logo em vários locais para evitar erro de pasta.
        Recomendo deixar em: static/logo_manaira.png
        """
        base = os.path.dirname(os.path.abspath(__file__))
        nomes = [
            "logo_manaira.png",
            "logo_manaira.jpg",
            "logo_manaira.jpeg",
            "logo_manaira.webp",
            "Logo_Manaira.png",
            "manaira.png",
            "supermercado_manaira.png",
            "WhatsApp_Image_2024-03-08_at_15.29.37-removebg-preview.png",
        ]
        pastas = [
            base,
            os.path.join(base, "static"),
            os.path.join(base, "assets"),
            os.path.join(base, "templates"),
            os.path.join(base, "TEMPLATES"),
            os.getcwd(),
            os.path.join(os.getcwd(), "static"),
            os.path.join(os.getcwd(), "assets"),
            os.path.join(os.getcwd(), "templates"),
            os.path.join(os.getcwd(), "TEMPLATES"),
        ]

        for pasta in pastas:
            for nome in nomes:
                caminho = os.path.join(pasta, nome)
                if os.path.exists(caminho):
                    return caminho

        # Última tentativa: procurar qualquer arquivo com "manaira" no nome dentro do projeto.
        for raiz, _, arquivos in os.walk(base):
            for arq in arquivos:
                nome_lower = arq.lower()
                if "manaira" in nome_lower and nome_lower.endswith((".png", ".jpg", ".jpeg", ".webp")):
                    return os.path.join(raiz, arq)

        return None

    buffer = BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=1.35 * cm,
        leftMargin=1.35 * cm,
        topMargin=4.15 * cm,
        bottomMargin=2.05 * cm
    )

    largura_pagina, altura_pagina = A4

    # Cores oficiais/tema Manaíra
    azul = colors.HexColor("#07306B")
    azul_escuro = colors.HexColor("#061F45")
    amarelo = colors.HexColor("#FFC400")
    vermelho = colors.HexColor("#D71920")
    verde = colors.HexColor("#16823A")
    laranja = colors.HexColor("#FF7A00")
    cinza_texto = colors.HexColor("#404651")
    cinza_linha = colors.HexColor("#BFC7D5")
    fundo_suave = colors.HexColor("#F3F6FA")
    fundo_amarelo = colors.HexColor("#FFF8E5")

    logo_path = caminho_logo_manaira()

    def desenhar_papel_timbrado(canvas, doc_obj):
        canvas.saveState()

        # Faixa azul superior
        canvas.setFillColor(azul)
        canvas.rect(0, altura_pagina - 88, largura_pagina, 88, stroke=0, fill=1)

        # Ondas/faixas amarelo e vermelho no topo
        canvas.setFillColor(amarelo)
        canvas.rect(0, altura_pagina - 102, largura_pagina, 15, stroke=0, fill=1)
        canvas.setFillColor(vermelho)
        canvas.rect(largura_pagina * 0.55, altura_pagina - 106, largura_pagina * 0.45, 7, stroke=0, fill=1)

        # Logo
        logo_x = 1.35 * cm
        logo_y = altura_pagina - 78
        logo_w = 3.9 * cm
        logo_h = 2.15 * cm

        if logo_path:
            try:
                canvas.drawImage(
                    logo_path,
                    logo_x,
                    logo_y,
                    width=logo_w,
                    height=logo_h,
                    preserveAspectRatio=True,
                    mask="auto"
                )
                texto_x = logo_x + logo_w + 0.45 * cm
            except Exception:
                texto_x = logo_x
        else:
            texto_x = logo_x

        # Nome e frase de efeito
        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Bold", 17)
        canvas.drawString(texto_x, altura_pagina - 38, "SUPERMERCADO MANAÍRA")
        canvas.setFont("Helvetica-Oblique", 10)
        canvas.setFillColor(amarelo)
        canvas.drawString(texto_x, altura_pagina - 55, "Você já é de casa")

        # Dados da empresa à direita
        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Bold", 9.2)
        canvas.drawRightString(largura_pagina - 1.35 * cm, altura_pagina - 35, "CONTROLE DE REBAIXAS")
        canvas.setFont("Helvetica", 7.8)
        canvas.drawRightString(largura_pagina - 1.35 * cm, altura_pagina - 50, "Av. João Câncio da Silva, 493 - Manaíra")
        canvas.drawRightString(largura_pagina - 1.35 * cm, altura_pagina - 62, "João Pessoa - PB, 58038-340")
        canvas.drawRightString(largura_pagina - 1.35 * cm, altura_pagina - 74, "CNPJ: 09.143.892/0001-54")

        # Linha separadora após cabeçalho
        canvas.setStrokeColor(azul)
        canvas.setLineWidth(1.2)
        canvas.line(1.35 * cm, altura_pagina - 113, largura_pagina - 1.35 * cm, altura_pagina - 113)

        # Marca d'água discreta
        canvas.setFillColor(colors.Color(0.02, 0.18, 0.42, alpha=0.035))
        canvas.setFont("Helvetica-Bold", 48)
        canvas.rotate(35)
        canvas.drawString(250, -95, "MANAÍRA")
        canvas.rotate(-35)

        # Rodapé timbrado
        canvas.setFillColor(azul)
        canvas.rect(0, 0, largura_pagina, 1.35 * cm, stroke=0, fill=1)
        canvas.setFillColor(vermelho)
        canvas.rect(0, 1.35 * cm, largura_pagina, 4, stroke=0, fill=1)
        canvas.setFillColor(amarelo)
        canvas.rect(0, 1.35 * cm + 4, largura_pagina * 0.52, 5, stroke=0, fill=1)

        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Oblique", 10)
        canvas.drawString(1.35 * cm, 0.55 * cm, "Você já é de casa")
        canvas.setFont("Helvetica", 8)
        canvas.drawRightString(largura_pagina - 1.35 * cm, 0.55 * cm, f"Página {doc_obj.page}")

        canvas.restoreState()

    styles = getSampleStyleSheet()

    titulo_style = ParagraphStyle(
        "TituloManaira",
        parent=styles["Title"],
        alignment=TA_CENTER,
        textColor=azul,
        fontSize=20,
        leading=24,
        spaceAfter=3
    )

    fornecedor_style = ParagraphStyle(
        "FornecedorManaira",
        parent=styles["Normal"],
        alignment=TA_CENTER,
        textColor=azul_escuro,
        fontSize=13,
        leading=16,
        spaceAfter=13
    )

    secao_style = ParagraphStyle(
        "SecaoManaira",
        parent=styles["Heading2"],
        textColor=azul,
        fontSize=14,
        leading=17,
        spaceBefore=8,
        spaceAfter=8
    )

    pequeno_style = ParagraphStyle(
        "PequenoManaira",
        parent=styles["Normal"],
        fontSize=8.4,
        leading=10.5,
        textColor=cinza_texto
    )

    valor_style = ParagraphStyle(
        "ValorManaira",
        parent=styles["Normal"],
        alignment=TA_CENTER,
        fontSize=12,
        leading=15
    )

    elementos = []

    periodo = formatar_data_br(mes) if mes else "Geral"
    nome_fornecedor = fornecedor[3] or "Fornecedor não informado"
    codigo_fornecedor = fornecedor[1] or "-"
    serie_fornecedor = fornecedor[2] or "-"

    elementos.append(Paragraph("CONTROLE DE REBAIXAS", titulo_style))
    elementos.append(Paragraph(f"Fornecedor: <font color='#D71920'><b>{nome_fornecedor}</b></font>", fornecedor_style))

    # Bloco de dados principais
    dados_info = [
        [
            Paragraph("<b>Código</b>", pequeno_style),
            Paragraph(str(codigo_fornecedor), pequeno_style),
            Paragraph("<b>Série</b>", pequeno_style),
            Paragraph(str(serie_fornecedor), pequeno_style),
            Paragraph("<b>Período</b>", pequeno_style),
            Paragraph(str(periodo), pequeno_style),
        ],
        [
            Paragraph("<b>Total de Rebaixas</b>", pequeno_style),
            Paragraph(f"<font color='#D71920'><b>{dinheiro(total_debitos)}</b></font>", pequeno_style),
            Paragraph("<b>Total de Pagamentos</b>", pequeno_style),
            Paragraph(f"<font color='#16823A'><b>{dinheiro(total_pagamentos)}</b></font>", pequeno_style),
            Paragraph("<b>Saldo Final</b>", pequeno_style),
            Paragraph(
                f"<font color='{'#16823A' if saldo >= 0 else '#D71920'}'><b>{dinheiro(saldo)}</b></font>",
                pequeno_style
            ),
        ]
    ]

    tabela_info = Table(
        dados_info,
        colWidths=[2.3 * cm, 2.7 * cm, 2.5 * cm, 3.0 * cm, 2.1 * cm, 3.7 * cm]
    )
    tabela_info.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), fundo_suave),
        ("BOX", (0, 0), (-1, -1), 0.9, cinza_linha),
        ("INNERGRID", (0, 0), (-1, -1), 0.35, cinza_linha),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    elementos.append(tabela_info)
    elementos.append(Spacer(1, 0.38 * cm))

    # Resumo destacado
    cor_saldo = "#16823A" if saldo >= 0 else "#D71920"
    dados_resumo = [
        [
            Paragraph("<b>TOTAL DE REBAIXAS</b>", pequeno_style),
            Paragraph("<b>TOTAL DE PAGAMENTOS</b>", pequeno_style),
            Paragraph("<b>SALDO FINAL</b>", pequeno_style),
        ],
        [
            Paragraph(f"<font color='#D71920'><b>{dinheiro(total_debitos)}</b></font>", valor_style),
            Paragraph(f"<font color='#16823A'><b>{dinheiro(total_pagamentos)}</b></font>", valor_style),
            Paragraph(f"<font color='{cor_saldo}'><b>{dinheiro(saldo)}</b></font>", valor_style),
        ]
    ]

    tabela_resumo = Table(dados_resumo, colWidths=[5.43 * cm, 5.43 * cm, 5.43 * cm])
    tabela_resumo.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), fundo_amarelo),
        ("BOX", (0, 0), (-1, -1), 1.0, amarelo),
        ("LINEBELOW", (0, 0), (-1, 0), 0.4, colors.HexColor("#E6D392")),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    elementos.append(tabela_resumo)
    elementos.append(Spacer(1, 0.45 * cm))

    def montar_tabela(titulo, linhas, cor_cabecalho, cor_valor):
        dados = [["Tipo", "Data", "Valor"]]
        for item in linhas:
            dados.append([
                Paragraph(str(item[0] or "-"), pequeno_style),
                Paragraph(formatar_data_br(item[1]), pequeno_style),
                Paragraph(
                    f"<font color='{cor_valor}'><b>{dinheiro(item[2])}</b></font>",
                    ParagraphStyle("ValorLinha", parent=pequeno_style, alignment=TA_RIGHT)
                )
            ])

        if len(dados) == 1:
            dados.append([
                Paragraph("-", pequeno_style),
                Paragraph("-", pequeno_style),
                Paragraph(dinheiro(0), ParagraphStyle("ValorLinhaZero", parent=pequeno_style, alignment=TA_RIGHT))
            ])

        tabela = Table(dados, colWidths=[7.6 * cm, 4.1 * cm, 4.6 * cm], repeatRows=1)
        tabela.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), cor_cabecalho),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.7),
            ("GRID", (0, 0), (-1, -1), 0.35, cinza_linha),
            ("BOX", (0, 0), (-1, -1), 0.75, cinza_linha),
            ("ALIGN", (0, 0), (-1, 0), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 7),
            ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ("TOPPADDING", (0, 0), (-1, -1), 5.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5.5),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, fundo_suave]),
        ]))

        return KeepTogether([Paragraph(titulo, secao_style), tabela])

    elementos.append(montar_tabela("REBAIXAS", debitos, laranja, "#D71920"))
    elementos.append(Spacer(1, 0.42 * cm))
    elementos.append(montar_tabela("PAGAMENTOS", pagamentos, verde, "#16823A"))

    doc.build(
        elementos,
        onFirstPage=desenhar_papel_timbrado,
        onLaterPages=desenhar_papel_timbrado
    )

    buffer.seek(0)

    nome_arquivo = f"balanco_{fornecedor[3].replace(' ', '_')}"
    if mes:
        nome_arquivo += f"_{mes}"
    nome_arquivo += ".pdf"

    return send_file(
        buffer,
        as_attachment=True,
        download_name=nome_arquivo,
        mimetype="application/pdf"
    )


# ---------------- FORNECEDORES (ADMIN) ----------------
@app.route("/add_fornecedor", methods=["POST"])
@admin_required
def add_fornecedor():
    codigo = request.form.get("codigo", "").strip()
    serie = request.form.get("serie", "").strip()
    nome = request.form.get("nome", "").strip()

    if not nome:
        flash("Informe o nome do fornecedor.", "erro")
        return redirect("/")

    conn = conectar()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO fornecedores (codigo, serie, nome) VALUES (?, ?, ?)",
        (codigo, serie, nome)
    )
    conn.commit()
    fornecedor_id = cursor.lastrowid
    conn.close()

    registrar_log("CRIAR", "fornecedor", fornecedor_id, f"Fornecedor criado: {nome}")
    flash("Fornecedor cadastrado com sucesso.", "ok")
    return redirect("/")


@app.route("/editar_fornecedor/<int:id>", methods=["GET", "POST"])
@admin_required
def editar_fornecedor(id):
    conn = conectar()
    cursor = conn.cursor()

    if request.method == "POST":
        codigo = request.form.get("codigo", "").strip()
        serie = request.form.get("serie", "").strip()
        nome = request.form.get("nome", "").strip()

        if not nome:
            conn.close()
            flash("Informe o nome do fornecedor.", "erro")
            return redirect(url_for("editar_fornecedor", id=id))

        cursor.execute(
            "UPDATE fornecedores SET codigo=?, serie=?, nome=? WHERE id=?",
            (codigo, serie, nome, id)
        )
        conn.commit()
        conn.close()

        registrar_log("ATUALIZAR", "fornecedor", id, f"Fornecedor editado: {nome}")
        flash("Fornecedor atualizado com sucesso.", "ok")
        return redirect("/")

    cursor.execute("SELECT id, codigo, serie, nome FROM fornecedores WHERE id=?", (id,))
    fornecedor = cursor.fetchone()
    conn.close()

    if not fornecedor:
        return "Fornecedor não encontrado", 404

    return render_template("editar_fornecedor.html", fornecedor=fornecedor)


@app.route("/deletar_fornecedor/<int:id>", methods=["POST"])
@admin_required
def deletar_fornecedor(id):
    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("SELECT nome FROM fornecedores WHERE id=?", (id,))
    fornecedor = cursor.fetchone()

    cursor.execute("DELETE FROM debitos WHERE fornecedor_id=?", (id,))
    cursor.execute("DELETE FROM pagamentos WHERE fornecedor_id=?", (id,))
    cursor.execute("DELETE FROM fornecedores WHERE id=?", (id,))

    conn.commit()
    conn.close()

    registrar_log("EXCLUIR", "fornecedor", id, f"Fornecedor excluído: {fornecedor[0] if fornecedor else id}")
    flash("Fornecedor excluído com sucesso.", "ok")
    return redirect("/")


# ---------------- DÉBITOS/PAGAMENTOS (ADMIN) ----------------
@app.route("/add_debito/<int:id>", methods=["POST"])
@admin_required
def add_debito(id):
    tipo = request.form.get("tipo", "").strip()
    data_texto = request.form.get("data", "").strip()
    data = interpretar_data(data_texto)
    arquivo = request.files.get("arquivo")
    usuario = usuario_logado()

    if not tipo:
        flash("Informe o tipo da rebaixa.", "erro")
        return redirect(f"/fornecedor/{id}")

    valido, mensagem = validar_data_lancamento(data)
    if not valido:
        flash(mensagem, "erro")
        return redirect(f"/fornecedor/{id}")

    try:
        valor = float(request.form.get("valor", "0"))
    except Exception:
        flash("Valor inválido.", "erro")
        return redirect(f"/fornecedor/{id}")

    if valor <= 0:
        flash("O valor precisa ser maior que zero.", "erro")
        return redirect(f"/fornecedor/{id}")

    nome_arquivo, nome_original = salvar_arquivo_upload(arquivo)

    conn = conectar()
    cursor = conn.cursor()

    cursor.execute(
        """
        INSERT INTO debitos (fornecedor_id, usuario_id, tipo, data, valor, arquivo, arquivo_original)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (id, usuario[0], tipo, data, valor, nome_arquivo, nome_original)
    )

    conn.commit()
    item_id = cursor.lastrowid
    conn.close()

    registrar_log("CRIAR", "debito", item_id, f"Débito criado para fornecedor {id}")
    flash("Rebaixa lançada com sucesso.", "ok")
    return redirect(f"/fornecedor/{id}")


@app.route("/add_pagamento/<int:id>", methods=["POST"])
@admin_required
def add_pagamento(id):
    tipo = request.form.get("tipo", "").strip()
    data_texto = request.form.get("data", "").strip()
    data = interpretar_data(data_texto)
    arquivo = request.files.get("arquivo")
    usuario = usuario_logado()

    if not tipo:
        flash("Informe o tipo do pagamento.", "erro")
        return redirect(f"/fornecedor/{id}")

    valido, mensagem = validar_data_lancamento(data)
    if not valido:
        flash(mensagem, "erro")
        return redirect(f"/fornecedor/{id}")

    try:
        valor = float(request.form.get("valor", "0"))
    except Exception:
        flash("Valor inválido.", "erro")
        return redirect(f"/fornecedor/{id}")

    if valor <= 0:
        flash("O valor precisa ser maior que zero.", "erro")
        return redirect(f"/fornecedor/{id}")

    nome_arquivo, nome_original = salvar_arquivo_upload(arquivo)

    conn = conectar()
    cursor = conn.cursor()

    cursor.execute(
        """
        INSERT INTO pagamentos (fornecedor_id, usuario_id, tipo, data, valor, arquivo, arquivo_original)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (id, usuario[0], tipo, data, valor, nome_arquivo, nome_original)
    )

    conn.commit()
    item_id = cursor.lastrowid
    conn.close()

    registrar_log("CRIAR", "pagamento", item_id, f"Pagamento criado para fornecedor {id}")
    flash("Pagamento lançado com sucesso.", "ok")
    return redirect(f"/fornecedor/{id}")


@app.route("/editar_debito/<int:item_id>/<int:fornecedor_id>", methods=["GET", "POST"])
@admin_required
def editar_debito(item_id, fornecedor_id):
    conn = conectar()
    cursor = conn.cursor()

    if request.method == "POST":
        tipo = request.form.get("tipo", "").strip()
        data_texto = request.form.get("data", "").strip()
        nova_data = interpretar_data(data_texto)

        if not tipo:
            conn.close()
            flash("Informe o tipo da rebaixa.", "erro")
            return redirect(f"/editar_debito/{item_id}/{fornecedor_id}")

        valido, mensagem = validar_data_lancamento(nova_data)
        if not valido:
            conn.close()
            flash(mensagem, "erro")
            return redirect(f"/editar_debito/{item_id}/{fornecedor_id}")

        try:
            valor = float(request.form.get("valor", "0"))
        except Exception:
            conn.close()
            flash("Valor inválido.", "erro")
            return redirect(f"/editar_debito/{item_id}/{fornecedor_id}")

        if valor <= 0:
            conn.close()
            flash("O valor precisa ser maior que zero.", "erro")
            return redirect(f"/editar_debito/{item_id}/{fornecedor_id}")

        arquivo = request.files.get("arquivo")
        if arquivo and arquivo.filename != "":
            nome_arquivo, nome_original = salvar_arquivo_upload(arquivo)
            cursor.execute(
                """
                UPDATE debitos
                SET tipo=?, data=?, valor=?, arquivo=?, arquivo_original=?
                WHERE id=?
                """,
                (tipo, nova_data, valor, nome_arquivo, nome_original, item_id)
            )
        else:
            cursor.execute(
                "UPDATE debitos SET tipo=?, data=?, valor=? WHERE id=?",
                (tipo, nova_data, valor, item_id)
            )

        conn.commit()
        conn.close()

        registrar_log("ATUALIZAR", "debito", item_id, f"Débito editado do fornecedor {fornecedor_id}")
        flash("Rebaixa atualizada com sucesso.", "ok")
        return redirect(f"/fornecedor/{fornecedor_id}")

    cursor.execute(
        "SELECT id, tipo, data, valor, arquivo FROM debitos WHERE id=?",
        (item_id,)
    )
    item = cursor.fetchone()
    conn.close()

    if not item:
        return "Débito não encontrado", 404

    return render_template(
        "editar.html",
        item=item,
        fornecedor_id=fornecedor_id,
        tipo_registro="débito"
    )


@app.route("/deletar_debito/<int:item_id>/<int:fornecedor_id>", methods=["POST"])
@admin_required
def deletar_debito(item_id, fornecedor_id):
    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("SELECT arquivo FROM debitos WHERE id=?", (item_id,))
    resultado = cursor.fetchone()

    if resultado and resultado[0]:
        caminho = os.path.join(app.config["UPLOAD_FOLDER"], resultado[0])
        if os.path.exists(caminho):
            os.remove(caminho)

    cursor.execute("DELETE FROM debitos WHERE id=?", (item_id,))

    conn.commit()
    conn.close()

    registrar_log("EXCLUIR", "debito", item_id, f"Débito excluído do fornecedor {fornecedor_id}")
    flash("Rebaixa excluída com sucesso.", "ok")
    return redirect(f"/fornecedor/{fornecedor_id}")


@app.route("/editar_pagamento/<int:item_id>/<int:fornecedor_id>", methods=["GET", "POST"])
@admin_required
def editar_pagamento(item_id, fornecedor_id):
    conn = conectar()
    cursor = conn.cursor()

    if request.method == "POST":
        tipo = request.form.get("tipo", "").strip()
        data_texto = request.form.get("data", "").strip()
        nova_data = interpretar_data(data_texto)

        if not tipo:
            conn.close()
            flash("Informe o tipo do pagamento.", "erro")
            return redirect(f"/editar_pagamento/{item_id}/{fornecedor_id}")

        valido, mensagem = validar_data_lancamento(nova_data)
        if not valido:
            conn.close()
            flash(mensagem, "erro")
            return redirect(f"/editar_pagamento/{item_id}/{fornecedor_id}")

        try:
            valor = float(request.form.get("valor", "0"))
        except Exception:
            conn.close()
            flash("Valor inválido.", "erro")
            return redirect(f"/editar_pagamento/{item_id}/{fornecedor_id}")

        if valor <= 0:
            conn.close()
            flash("O valor precisa ser maior que zero.", "erro")
            return redirect(f"/editar_pagamento/{item_id}/{fornecedor_id}")

        arquivo = request.files.get("arquivo")
        if arquivo and arquivo.filename != "":
            nome_arquivo, nome_original = salvar_arquivo_upload(arquivo)
            cursor.execute(
                """
                UPDATE pagamentos
                SET tipo=?, data=?, valor=?, arquivo=?, arquivo_original=?
                WHERE id=?
                """,
                (tipo, nova_data, valor, nome_arquivo, nome_original, item_id)
            )
        else:
            cursor.execute(
                "UPDATE pagamentos SET tipo=?, data=?, valor=? WHERE id=?",
                (tipo, nova_data, valor, item_id)
            )

        conn.commit()
        conn.close()

        registrar_log("ATUALIZAR", "pagamento", item_id, f"Pagamento editado do fornecedor {fornecedor_id}")
        flash("Pagamento atualizado com sucesso.", "ok")
        return redirect(f"/fornecedor/{fornecedor_id}")

    cursor.execute(
        "SELECT id, tipo, data, valor, arquivo FROM pagamentos WHERE id=?",
        (item_id,)
    )
    item = cursor.fetchone()
    conn.close()

    if not item:
        return "Pagamento não encontrado", 404

    return render_template(
        "editar.html",
        item=item,
        fornecedor_id=fornecedor_id,
        tipo_registro="pagamento"
    )


@app.route("/deletar_pagamento/<int:item_id>/<int:fornecedor_id>", methods=["POST"])
@admin_required
def deletar_pagamento(item_id, fornecedor_id):
    conn = conectar()
    cursor = conn.cursor()

    cursor.execute("SELECT arquivo FROM pagamentos WHERE id=?", (item_id,))
    resultado = cursor.fetchone()

    if resultado and resultado[0]:
        caminho = os.path.join(app.config["UPLOAD_FOLDER"], resultado[0])
        if os.path.exists(caminho):
            os.remove(caminho)

    cursor.execute("DELETE FROM pagamentos WHERE id=?", (item_id,))

    conn.commit()
    conn.close()

    registrar_log("EXCLUIR", "pagamento", item_id, f"Pagamento excluído do fornecedor {fornecedor_id}")
    flash("Pagamento excluído com sucesso.", "ok")
    return redirect(f"/fornecedor/{fornecedor_id}")


if __name__ == "__main__":
    app.run(debug=True)