"""OrgEduc - Gestão de Redes. Flask + PostgreSQL (Neon). Sem DATABASE_URL usa SQLite local."""
import csv, io, json, os, re, secrets, sqlite3, time
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal
from functools import wraps
from flask import Flask, Response, abort, flash, g, jsonify, redirect, render_template, request, session, url_for
from markupsafe import Markup, escape
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash
try:
    import psycopg
    from psycopg.rows import dict_row
except ImportError:
    psycopg = None
try:
    from zoneinfo import ZoneInfo
except ImportError:
    ZoneInfo = None
try:
    import openpyxl
except ImportError:
    openpyxl = None

DATABASE_URL = os.environ.get("DATABASE_URL", "")
PG = DATABASE_URL.startswith("postgres")
ERR = (sqlite3.IntegrityError,) + ((psycopg.IntegrityError,) if psycopg else ())
from icons import ICONS, ICO_PONTO
VERSAO = "1.0.0"
app = Flask(__name__)
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1)
app.jinja_env.globals.update(ICONS=ICONS, ICO_PONTO=ICO_PONTO)
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(32)
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax", SESSION_COOKIE_SECURE=bool(os.environ.get("RENDER")), MAX_CONTENT_LENGTH=8 * 1024 * 1024)

# ---------------------------------------------------------------- banco
DDL = [
"CREATE TABLE IF NOT EXISTS usuarios(id {PK}, nome TEXT NOT NULL, email TEXT UNIQUE NOT NULL, senha_hash TEXT NOT NULL, papel TEXT NOT NULL DEFAULT 'usuario' CHECK(papel IN ('admin','usuario')), criado_em TIMESTAMP)",
"CREATE TABLE IF NOT EXISTS salas(id {PK}, nome TEXT UNIQUE NOT NULL, andar TEXT, responsavel TEXT, descricao TEXT, criado_em TIMESTAMP)",
"CREATE TABLE IF NOT EXISTS categorias_cabo(id {PK}, nome TEXT UNIQUE NOT NULL, cor TEXT, comp_max DOUBLE PRECISION)",
"CREATE TABLE IF NOT EXISTS categorias_ponto(id {PK}, nome TEXT UNIQUE NOT NULL, icone TEXT, cor TEXT)",
"CREATE TABLE IF NOT EXISTS faixas(id {PK}, sala_id INTEGER NOT NULL REFERENCES salas(id) ON DELETE CASCADE, vlan TEXT, faixa_ip TEXT)",
"""CREATE TABLE IF NOT EXISTS equipamentos(id {PK}, nome TEXT UNIQUE NOT NULL, tipo TEXT NOT NULL, sala_id INTEGER NOT NULL REFERENCES salas(id), rack_id INTEGER REFERENCES equipamentos(id),
  fabricante TEXT, modelo TEXT, numero_serie TEXT, ip TEXT, qtd_portas INTEGER, status TEXT, patrimonio TEXT, garantia_ate TEXT, extras TEXT, observacao TEXT, criado_em TIMESTAMP)""",
"""CREATE TABLE IF NOT EXISTS pontos(id {PK}, codigo TEXT UNIQUE NOT NULL, sala_id INTEGER NOT NULL REFERENCES salas(id), localizacao TEXT, categoria_ponto_id INTEGER REFERENCES categorias_ponto(id),
  patch_panel_id INTEGER REFERENCES equipamentos(id), porta_pp INTEGER, switch_id INTEGER REFERENCES equipamentos(id), porta_sw INTEGER, categoria_id INTEGER REFERENCES categorias_cabo(id),
  comprimento_m DOUBLE PRECISION, maquina_id INTEGER UNIQUE REFERENCES equipamentos(id) ON DELETE SET NULL, status TEXT, observacao TEXT, criado_em TIMESTAMP,
  UNIQUE(patch_panel_id, porta_pp), UNIQUE(switch_id, porta_sw))""",
"""CREATE TABLE IF NOT EXISTS limites(id {PK}, categoria_id INTEGER NOT NULL REFERENCES categorias_cabo(id) ON DELETE CASCADE, parametro TEXT NOT NULL,
  tipo TEXT NOT NULL CHECK(tipo IN ('max','min')), limite DOUBLE PRECISION NOT NULL, unidade TEXT, UNIQUE(categoria_id, parametro))""",
"CREATE TABLE IF NOT EXISTS testes(id {PK}, ponto_id INTEGER NOT NULL REFERENCES pontos(id) ON DELETE CASCADE, norma TEXT, tecnico TEXT, observacao TEXT, resultado TEXT NOT NULL, criado_em TIMESTAMP)",
"CREATE TABLE IF NOT EXISTS medicoes(id {PK}, teste_id INTEGER NOT NULL REFERENCES testes(id) ON DELETE CASCADE, parametro TEXT NOT NULL, valor DOUBLE PRECISION NOT NULL, limite DOUBLE PRECISION NOT NULL, tipo TEXT NOT NULL, unidade TEXT, resultado TEXT NOT NULL)",
"CREATE TABLE IF NOT EXISTS config(chave TEXT PRIMARY KEY, valor TEXT)"]
ORDEM = ["salas", "categorias_cabo", "categorias_ponto", "faixas", "equipamentos", "pontos", "limites", "testes", "medicoes"]

def agora(): return datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")

def conn():
    if "db" not in g:
        if PG:
            g.db = psycopg.connect(DATABASE_URL, row_factory=dict_row, connect_timeout=20, prepare_threshold=None)
        else:
            g.db = sqlite3.connect(os.environ.get("SQLITE_PATH") or os.path.join(os.path.dirname(os.path.abspath(__file__)), "orgeduc_v3.db"))
            g.db.row_factory = sqlite3.Row
            g.db.execute("PRAGMA foreign_keys=ON")
    return g.db

def conv(v):
    if isinstance(v, Decimal): return float(v)
    if isinstance(v, datetime): return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date): return v.isoformat()
    return v

def x(sql, a=()):
    cur = conn().execute(sql if PG else sql.replace("%s", "?"), tuple(a))
    return [{k: conv(v) for k, v in dict(r).items()} for r in cur.fetchall()] if cur.description else []
q = x

def run(sql, a=()):
    try:
        r = x(sql, a); conn().commit(); return r
    except Exception:
        conn().rollback(); raise

@app.teardown_appcontext
def fechar(_):
    d = g.pop("db", None)
    if d: d.close()

# ---------------------------------------------------------------- ajustes
DEF = dict(instituicao="", responsavel="", endereco="", logo="", fuso="America/Fortaleza", fmt_data="dd/mm/aaaa", fmt_hora="24",
    status_ponto=[dict(nome="Operacional", cor="#22c55e"), dict(nome="Atenção", cor="#f59e0b"), dict(nome="Crítico", cor="#ef4444")],
    status_equip=[dict(nome="Em operação", cor="#22c55e"), dict(nome="Em manutenção", cor="#f59e0b"), dict(nome="Com falha", cor="#ef4444")],
    pp_portas=24, sw_portas=24, eti_prefixo="PT-", nom_formato="01", nom_pp="PP", nom_sw="SW", nom_rack="RACK", nom_sala="SALA",
    eti_modelos=[dict(nome="9 × 25 mm", larg=25, alt=9), dict(nome="12 × 50 mm", larg=50, alt=12), dict(nome="25 × 50 mm", larg=50, alt=25), dict(nome="Folha A4 com 30 etiquetas", larg=70, alt=29.7)],
    eti_nome=True, eti_pp=True, eti_sw=True, eti_logo=False, eti_fonte=9, eti_margem=1, eti_modelo=0,
    tipos_extra=[], fabricantes=[], garantia_dias=30, campos_extras=[], crit_comprimento="", crit_atenuacao="", crit_rl="", crit_next="",
    obrig=[], tecnicos=[], norma="TIA/EIA-568-C", not_falhas=True, not_reprovados=True, not_garantia=True, not_semteste=True, not_semteste_dias=30, not_silenciar=False)
NORMAS = ["TIA/EIA-568-C", "TIA-568.2-D", "ISO/IEC 11801", "ABNT NBR 14565", "Outra"]
FUSOS = ["America/Fortaleza", "America/Sao_Paulo", "America/Manaus", "America/Rio_Branco", "America/Noronha", "UTC"]
PARAMS = ["Comprimento", "Atenuação", "Perda de retorno", "NEXT"]
PARAM_INFO = {"Comprimento": ("max", "m", "crit_comprimento"), "Atenuação": ("max", "dB", "crit_atenuacao"), "Perda de retorno": ("min", "dB", "crit_rl"), "NEXT": ("min", "dB", "crit_next"), "Mapa de fios": ("min", "", None)}
ICONES = ["Tomada", "Telefone", "Wi-Fi", "Câmera", "Impressora", "Computador", "Outro"]

def cfg():
    if "cfg" not in g:
        c = json.loads(json.dumps(DEF))
        try:
            for r in q("SELECT chave, valor FROM config"):
                if r["chave"] in c:
                    try: c[r["chave"]] = json.loads(r["valor"])
                    except (ValueError, TypeError): pass
        except Exception:
            conn().rollback()
        g.cfg = c
    return g.cfg

def setcfg(chave, valor):
    x("INSERT INTO config(chave,valor) VALUES(%s,%s) ON CONFLICT(chave) DO UPDATE SET valor=excluded.valor", (chave, json.dumps(valor)))
    g.pop("cfg", None)

def semear():
    if not q("SELECT 1 FROM categorias_cabo LIMIT 1"):
        for n, c in (("Cat5e", "#2563eb"), ("Cat6", "#16a34a"), ("Cat6A", "#f59e0b"), ("Outro", "#6b7280")): x("INSERT INTO categorias_cabo(nome,cor) VALUES(%s,%s)", (n, c))
    if not q("SELECT 1 FROM categorias_ponto LIMIT 1"):
        for n, i, c in (("Dados", "Tomada", "#2563eb"), ("Voz", "Telefone", "#7c3aed"), ("Wi-Fi", "Wi-Fi", "#f59e0b"), ("Câmera", "Câmera", "#ef4444"), ("Impressora", "Impressora", "#6b7280")):
            x("INSERT INTO categorias_ponto(nome,icone,cor) VALUES(%s,%s,%s)", (n, i, c))
    conn().commit()

def init_db():
    with app.app_context():
        for s in DDL: x(s.replace("{PK}", "SERIAL PRIMARY KEY" if PG else "INTEGER PRIMARY KEY AUTOINCREMENT"))
        conn().commit(); semear()
        em, pw = os.environ.get("ADMIN_EMAIL"), os.environ.get("ADMIN_PASSWORD")
        if em and pw and not q("SELECT 1 FROM usuarios LIMIT 1"):
            run("INSERT INTO usuarios(nome,email,senha_hash,papel,criado_em) VALUES(%s,%s,%s,'admin',%s)", (os.environ.get("ADMIN_NOME", "Administrador"), em.strip().lower(), generate_password_hash(pw), agora()))

# ---------------------------------------------------------------- datas e formatos
def parse_ts(v):
    if not v: return None
    try: return datetime.fromisoformat(str(v).replace(" ", "T")[:19])
    except ValueError: return None

def tzl():
    try: return ZoneInfo(cfg()["fuso"])
    except Exception: return timezone(timedelta(hours=-3))

def local(v):
    d = parse_ts(v)
    return d.replace(tzinfo=timezone.utc).astimezone(tzl()) if d else None

@app.template_filter("dt")
def f_dt(v, hora=True):
    d = local(v)
    if not d: return "—"
    c = cfg(); fd = {"dd/mm/aaaa": "%d/%m/%Y", "mm/dd/aaaa": "%m/%d/%Y"}.get(c["fmt_data"], "%Y-%m-%d")
    return d.strftime(fd + ((" " + ("%H:%M" if c["fmt_hora"] == "24" else "%I:%M %p")) if hora else ""))

@app.template_filter("dia")
def f_dia(v):
    d = parse_ts(v)
    if not d: return "—"
    c = cfg(); return d.strftime({"dd/mm/aaaa": "%d/%m/%Y", "mm/dd/aaaa": "%m/%d/%Y"}.get(c["fmt_data"], "%Y-%m-%d"))

@app.template_filter("num")
def f_num(v):
    if v is None or v == "": return "—"
    try: return ("%g" % float(v)).replace(".", ",")
    except (TypeError, ValueError): return str(v)

# ---------------------------------------------------------------- autenticação
def usuario():
    if "uid" not in session: return None
    if "u" not in g:
        r = q("SELECT id,nome,email,papel FROM usuarios WHERE id=%s", (session["uid"],))
        g.u = r[0] if r else None
    return g.u

def precisa_login(f):
    @wraps(f)
    def w(*a, **k):
        if not usuario():
            session.pop("uid", None); return redirect(url_for("entrar", next=request.path))
        return f(*a, **k)
    return w

def eh_admin():
    u = usuario(); return bool(u and u["papel"] == "admin")

def exigir_admin():
    if not eh_admin(): abort(403)

@app.errorhandler(403)
def proibido(_):
    flash("Apenas administradores podem fazer isso.", "erro"); return redirect(request.referrer or url_for("salas"))

@app.errorhandler(413)
def grande(_):
    flash("Arquivo grande demais (limite de 8 MB).", "erro"); return redirect(request.referrer or url_for("salas"))

@app.before_request
def csrf():
    session.setdefault("csrf", secrets.token_hex(16))
    if request.method == "POST":
        if not secrets.compare_digest(request.form.get("_csrf", ""), session["csrf"]): abort(400)
        if request.endpoint not in LIVRES and not eh_admin(): abort(403)

LIVRES = {"entrar", "criar_conta", "sair", "conta_nome", "conta_senha"}
MENU = []

@app.context_processor
def ctx():
    eu = usuario()
    return dict(eu=eu, admin=eh_admin(), menu=MENU, cfg=cfg() if eu else DEF, notifs=notificacoes, versao=VERSAO, tok=Markup('<input type="hidden" name="_csrf" value="%s">' % session.get("csrf", "")))

TENT = {}
EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

def criar_usuario(nome, email, senha, papel="usuario"):
    nome, email = nome.strip(), email.strip().lower()
    if not nome: raise ValueError("Informe o nome.")
    if not EMAIL.match(email): raise ValueError("E-mail inválido.")
    if len(senha) < 8: raise ValueError("A senha precisa ter pelo menos 8 caracteres.")
    if not q("SELECT 1 FROM usuarios LIMIT 1"): papel = "admin"
    try:
        run("INSERT INTO usuarios(nome,email,senha_hash,papel,criado_em) VALUES(%s,%s,%s,%s,%s)", (nome, email, generate_password_hash(senha), papel, agora()))
    except ERR:
        raise ValueError("Esse e-mail já está cadastrado.")
    return q("SELECT id FROM usuarios WHERE email=%s", (email,))[0]["id"]

def entrar_sessao(uid):
    session.clear(); session["uid"] = uid; session["csrf"] = secrets.token_hex(16)

@app.route("/entrar", methods=["GET", "POST"])
def entrar():
    if usuario(): return redirect(url_for("painel"))
    erro = None
    if request.method == "POST":
        ip, t = request.remote_addr, time.time()
        TENT[ip] = [a for a in TENT.get(ip, []) if t - a < 300]
        if len(TENT[ip]) >= 6: erro = "Muitas tentativas. Aguarde alguns minutos."
        else:
            r = q("SELECT * FROM usuarios WHERE email=%s", (request.form.get("email", "").strip().lower(),))
            if r and check_password_hash(r[0]["senha_hash"], request.form.get("senha", "")):
                entrar_sessao(r[0]["id"]); nxt = request.args.get("next", "")
                return redirect(nxt if nxt.startswith("/") and not nxt.startswith("//") else url_for("painel"))
            TENT[ip].append(t); erro = "E-mail ou senha incorretos."
    return render_template("auth.html", modo="entrar", erro=erro, primeiro=not q("SELECT 1 FROM usuarios LIMIT 1"))

@app.route("/criar-conta", methods=["GET", "POST"])
def criar_conta():
    if usuario(): return redirect(url_for("painel"))
    erro, f = None, request.form
    if request.method == "POST":
        try:
            if f.get("senha") != f.get("senha2"): raise ValueError("As senhas não conferem.")
            entrar_sessao(criar_usuario(f.get("nome", ""), f.get("email", ""), f.get("senha", ""))); return redirect(url_for("painel"))
        except ValueError as e: erro = str(e)
    return render_template("auth.html", modo="criar", erro=erro, primeiro=not q("SELECT 1 FROM usuarios LIMIT 1"))

@app.route("/sair", methods=["POST"])
def sair():
    session.clear(); return redirect(url_for("entrar"))

@app.route("/")
@precisa_login
def inicio():
    dest = {"salas": "salas", "redes": "pontos", "equipamentos": "equipamentos", "relatorios": "relatorios"}.get(request.cookies.get("inicio", "painel"), "painel")
    return redirect(url_for(dest))

@app.route("/inicio")
@precisa_login
def painel():
    pts, eqs = todos_pontos(), q("SELECT tipo,status FROM equipamentos")
    tot = dict(salas=q("SELECT COUNT(*) n FROM salas")[0]["n"], pontos=len(pts), eq=len(eqs), ok=sum(p["ultimo"] == "PASS" for p in pts), fail=sum(p["ultimo"] == "FAIL" for p in pts), sem=sum(p["ultimo"] is None for p in pts),
               nc=sum(not (p["patch_panel_id"] and p["switch_id"]) for p in pts))
    rec = q("SELECT t.*, p.codigo, s.nome AS sala FROM testes t JOIN pontos p ON p.id=t.ponto_id JOIN salas s ON s.id=p.sala_id ORDER BY t.id DESC LIMIT 6")
    return render_template("painel.html", tot=tot, rec=rec, hora=int(datetime.now(tzl()).strftime("%H")), por_tipo=Counter(e["tipo"] for e in eqs).most_common(6))

# ---------------------------------------------------------------- utilidades
def nz(v):
    if isinstance(v, str): v = v.strip()
    return v or None
def ni(v):
    try: return int(str(v).strip())
    except (TypeError, ValueError): return None
def nf(v):
    try: return float(str(v).strip().replace(",", "."))
    except (TypeError, ValueError): return None
def seguro(u): return u if u and u.startswith("/") and not u.startswith("//") else None
def volta(padrao, **k): return redirect(seguro(request.form.get("volta")) or url_for(padrao, **k))
def ex(sql, a=()): return conn().execute(sql if PG else sql.replace("%s", "?"), tuple(a))
def ins(sql, a=()):
    c = ex(sql + (" RETURNING id" if PG else ""), a)
    return c.fetchone()["id"] if PG else c.lastrowid
def lista_txt(v): return [l.strip() for l in (v or "").splitlines() if l.strip()]
def st_nome(lista, i): return lista[i]["nome"] if len(lista) > i else None

MAQ = ["Notebook", "PC novo", "PC reaproveitado"]
BASE_TIPOS = ["Switch", "Patch panel", "Rack"] + MAQ + ["Outro"]
def tipos_todos(): return BASE_TIPOS + [t for t in cfg()["tipos_extra"] if t not in BASE_TIPOS]

def fmt_num(n, formato):
    return str(n).zfill(len(formato)) if formato.isdigit() and formato.startswith("0") else str(n)

def sugestoes():
    c, s = cfg(), {}
    cont = Counter(r["tipo"] for r in q("SELECT tipo FROM equipamentos"))
    for tipo, pre in (("Switch", c["nom_sw"]), ("Patch panel", c["nom_pp"]), ("Rack", c["nom_rack"])):
        s[tipo] = pre + fmt_num(cont.get(tipo, 0) + 1, c["nom_formato"])
    s["_sala"] = c["nom_sala"] + fmt_num(q("SELECT COUNT(*) n FROM salas")[0]["n"] + 1, c["nom_formato"])
    s["_ponto"] = c["eti_prefixo"] + str(q("SELECT COUNT(*) n FROM pontos")[0]["n"] + 1).zfill(3)
    return s

# ---------------------------------------------------------------- salas
@app.route("/salas")
@precisa_login
def salas():
    qs, o = request.args.get("q", "").strip().lower(), request.args.get("o", "az")
    pts = todos_pontos(); eq = q("SELECT sala_id FROM equipamentos")
    rows = q("SELECT * FROM salas")
    for r in rows:
        mine = [p for p in pts if p["sala_id"] == r["id"]]
        r.update(n_pontos=len(mine), n_pass=sum(p["ultimo"] == "PASS" for p in mine), n_fail=sum(p["ultimo"] == "FAIL" for p in mine),
                 n_sem=sum(p["ultimo"] is None for p in mine), n_equip=sum(e["sala_id"] == r["id"] for e in eq))
    if qs: rows = [r for r in rows if qs in " ".join(str(r.get(k) or "") for k in ("nome", "andar", "responsavel", "descricao")).lower()]
    rows.sort(key=lambda r: r["nome"].lower(), reverse=(o == "za"))
    if o == "recente": rows.sort(key=lambda r: r["id"], reverse=True)
    return render_template("salas.html", rows=rows, qs=qs, o=o, sug=sugestoes(), total=q("SELECT COUNT(*) n FROM salas")[0]["n"])

@app.post("/salas/salvar")
@precisa_login
def sala_salvar():
    f = request.form; nome = nz(f.get("nome"))
    if not nome:
        flash("Informe o nome da sala.", "erro"); return volta("salas")
    v = (nome, nz(f.get("andar")), nz(f.get("responsavel")), nz(f.get("descricao")))
    try:
        if f.get("id"): run("UPDATE salas SET nome=%s,andar=%s,responsavel=%s,descricao=%s WHERE id=%s", v + (ni(f["id"]),))
        else: run("INSERT INTO salas(nome,andar,responsavel,descricao,criado_em) VALUES(%s,%s,%s,%s,%s)", v + (agora(),))
        flash("Sala salva.", "ok")
    except ERR: flash("Já existe uma sala com esse nome.", "erro")
    return volta("salas")

@app.post("/salas/<int:i>/excluir")
@precisa_login
def sala_excluir(i):
    try: run("DELETE FROM salas WHERE id=%s", (i,)); flash("Sala excluída.", "ok")
    except ERR: flash("Essa sala ainda tem pontos ou equipamentos. Remova-os primeiro.", "erro")
    return redirect(url_for("salas"))

@app.route("/salas/<int:i>")
@precisa_login
def sala(i):
    r = q("SELECT * FROM salas WHERE id=%s", (i,))
    if not r: abort(404)
    pts = [p for p in todos_pontos() if p["sala_id"] == i]
    return render_template("sala.html", s=r[0], pts=pts, eqs=listar_equip(sala=i), faixas=q("SELECT * FROM faixas WHERE sala_id=%s ORDER BY id", (i,)))

# ---------------------------------------------------------------- equipamentos
GRUPOS = [("todos", "Todos"), ("switch", "Switches"), ("pp", "Patch panels"), ("rack", "Racks"), ("maq", "Máquinas"), ("outros", "Outros")]
def grupo_de(t): return "switch" if t == "Switch" else "pp" if t == "Patch panel" else "rack" if t == "Rack" else "maq" if t in MAQ else "outros"

def listar_equip(sala=None):
    rows = q("""SELECT e.*, s.nome AS sala, r.nome AS rack,
      (SELECT COUNT(*) FROM pontos p WHERE p.patch_panel_id=e.id OR p.switch_id=e.id OR p.maquina_id=e.id) AS usados
      FROM equipamentos e JOIN salas s ON s.id=e.sala_id LEFT JOIN equipamentos r ON r.id=e.rack_id ORDER BY s.nome, e.tipo, e.nome""")
    for r in rows:
        r["grupo"] = grupo_de(r["tipo"])
        try: r["extras"] = json.loads(r["extras"]) if r["extras"] else {}
        except ValueError: r["extras"] = {}
    return [r for r in rows if not sala or r["sala_id"] == sala]

@app.route("/equipamentos")
@precisa_login
def equipamentos():
    a, c = request.args, cfg()
    aba = a.get("aba", "todos"); rows = listar_equip()
    kp = dict(total=len(rows))
    for i, k in enumerate(("operacao", "manut", "falha")): kp[k] = sum(r["status"] == st_nome(c["status_equip"], i) for r in rows if st_nome(c["status_equip"], i))
    cont = {g: sum(r["grupo"] == g for r in rows) for g, _ in GRUPOS if g != "todos"}; cont["todos"] = len(rows)
    vis = [r for r in rows if aba == "todos" or r["grupo"] == aba]
    qs = a.get("q", "").strip().lower()
    if qs: vis = [r for r in vis if qs in " ".join(str(r.get(k) or "") for k in ("nome", "tipo", "modelo", "numero_serie", "ip", "fabricante", "patrimonio", "sala")).lower()]
    for campo, col in (("sala", "sala_id"), ("rack", "rack_id")):
        if ni(a.get(campo)): vis = [r for r in vis if r[col] == ni(a[campo])]
    if a.get("status"): vis = [r for r in vis if r["status"] == a["status"]]
    if a.get("tipo"): vis = [r for r in vis if r["tipo"] == a["tipo"]]
    if a.get("fab"): vis = [r for r in vis if (r["fabricante"] or "") == a["fab"]]
    fabs = sorted({r["fabricante"] for r in rows if r["fabricante"]} | set(c["fabricantes"]))
    return render_template("equipamentos.html", rows=vis, kp=kp, aba=aba, cont=cont, grupos=GRUPOS, fabs=fabs, a=a, tipos=tipos_todos(), salas_l=q("SELECT id,nome FROM salas ORDER BY nome"),
        racks=[r for r in rows if r["tipo"] == "Rack"], sug=sugestoes(), vista=a.get("v", "lista"), maq=MAQ)

@app.post("/equipamentos/salvar")
@precisa_login
def equip_salvar():
    f, c = request.form, cfg(); pid = ni(f.get("id")) or 0
    nome, tipo, sala_id = nz(f.get("nome")), nz(f.get("tipo")), ni(f.get("sala_id"))
    if not (nome and tipo and sala_id):
        flash("Preencha nome, tipo e sala.", "erro"); return volta("equipamentos")
    if tipo not in tipos_todos():
        flash("Tipo inválido.", "erro"); return volta("equipamentos")
    rack = ni(f.get("rack_id")) if tipo != "Rack" else None
    if rack and not q("SELECT 1 FROM equipamentos WHERE id=%s AND tipo='Rack'", (rack,)): rack = None
    extras = {n: nz(f.get("x_%d" % i)) for i, n in enumerate(c["campos_extras"]) if nz(f.get("x_%d" % i))}
    gar = nz(f.get("garantia_ate"))
    if not gar and c["garantia_dias"] and nz(f.get("comprado_em")): gar = None
    v = (nome, tipo, sala_id, rack, nz(f.get("fabricante")), nz(f.get("modelo")), nz(f.get("numero_serie")), nz(f.get("ip")), ni(f.get("qtd_portas")),
         nz(f.get("status")) or st_nome(c["status_equip"], 0), nz(f.get("patrimonio")), gar, json.dumps(extras, ensure_ascii=False) if extras else None, nz(f.get("observacao")))
    try:
        if pid: run("UPDATE equipamentos SET nome=%s,tipo=%s,sala_id=%s,rack_id=%s,fabricante=%s,modelo=%s,numero_serie=%s,ip=%s,qtd_portas=%s,status=%s,patrimonio=%s,garantia_ate=%s,extras=%s,observacao=%s WHERE id=%s", v + (pid,))
        else: run("INSERT INTO equipamentos(nome,tipo,sala_id,rack_id,fabricante,modelo,numero_serie,ip,qtd_portas,status,patrimonio,garantia_ate,extras,observacao,criado_em) VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)", v + (agora(),))
        flash("Equipamento salvo.", "ok")
    except ERR: flash("Já existe um equipamento com esse nome.", "erro")
    return volta("equipamentos")

@app.post("/equipamentos/<int:i>/excluir")
@precisa_login
def equip_excluir(i):
    try: run("DELETE FROM equipamentos WHERE id=%s", (i,)); flash("Equipamento excluído.", "ok")
    except ERR: flash("Esse equipamento está em uso (ponto ou rack). Desvincule antes de excluir.", "erro")
    return volta("equipamentos")

# ---------------------------------------------------------------- pontos (Redes)
PSQL = """SELECT p.*, s.nome AS sala, pp.nome AS pp_nome, pp.rack_id AS pp_rack, sw.nome AS sw_nome, cc.nome AS cat, cc.cor AS cat_cor,
 cp.nome AS tipo_nome, cp.cor AS tipo_cor, cp.icone AS tipo_icone, m.nome AS maquina,
 (SELECT t.resultado FROM testes t WHERE t.ponto_id=p.id ORDER BY t.id DESC LIMIT 1) AS ultimo,
 (SELECT t.criado_em FROM testes t WHERE t.ponto_id=p.id ORDER BY t.id DESC LIMIT 1) AS ultimo_em
 FROM pontos p JOIN salas s ON s.id=p.sala_id LEFT JOIN equipamentos pp ON pp.id=p.patch_panel_id LEFT JOIN equipamentos sw ON sw.id=p.switch_id
 LEFT JOIN categorias_cabo cc ON cc.id=p.categoria_id LEFT JOIN categorias_ponto cp ON cp.id=p.categoria_ponto_id LEFT JOIN equipamentos m ON m.id=p.maquina_id"""

def todos_pontos(): return q(PSQL + " ORDER BY s.nome, p.codigo")

def filtra_pontos(rows, a):
    for campo, col in (("sala", "sala_id"), ("pp", "patch_panel_id"), ("rack", "pp_rack"), ("cat", "categoria_id"), ("tipo", "categoria_ponto_id")):
        if ni(a.get(campo)): rows = [r for r in rows if r[col] == ni(a[campo])]
    if a.get("status"): rows = [r for r in rows if r["status"] == a["status"]]
    res = a.get("res")
    if res == "SEM": rows = [r for r in rows if r["ultimo"] is None]
    elif res in ("PASS", "FAIL"): rows = [r for r in rows if r["ultimo"] == res]
    if a.get("nc"): rows = [r for r in rows if not (r["patch_panel_id"] and r["switch_id"])]
    if a.get("de"): rows = [r for r in rows if r["ultimo_em"] and r["ultimo_em"][:10] >= a["de"]]
    if a.get("ate"): rows = [r for r in rows if r["ultimo_em"] and r["ultimo_em"][:10] <= a["ate"]]
    qs = a.get("q", "").strip().lower()
    if qs: rows = [r for r in rows if qs in " ".join(str(r.get(k) or "") for k in ("codigo", "localizacao", "sala", "maquina", "pp_nome", "sw_nome", "cat", "observacao")).lower()]
    return rows

def listas_form():
    eq = q("SELECT id,nome,tipo,sala_id,qtd_portas FROM equipamentos ORDER BY nome")
    return dict(salas_l=q("SELECT id,nome FROM salas ORDER BY nome"), pps=[e for e in eq if e["tipo"] == "Patch panel"], sws=[e for e in eq if e["tipo"] == "Switch"],
        maqs=[e for e in eq if e["tipo"] in MAQ], racks=[e for e in eq if e["tipo"] == "Rack"], cabos=q("SELECT * FROM categorias_cabo ORDER BY nome"), tipos_p=q("SELECT * FROM categorias_ponto ORDER BY nome"))

@app.route("/pontos")
@precisa_login
def pontos():
    a = request.args; todos = todos_pontos(); rows = filtra_pontos(todos, a)
    kp = dict(total=len(todos), pass_=sum(r["ultimo"] == "PASS" for r in todos), fail=sum(r["ultimo"] == "FAIL" for r in todos), sem=sum(r["ultimo"] is None for r in todos),
              nc=sum(not (r["patch_panel_id"] and r["switch_id"]) for r in todos))
    return render_template("pontos.html", rows=rows, kp=kp, a=a, vista=a.get("v", "lista"), sug=sugestoes(), **listas_form())

@app.route("/pontos/<int:i>")
@precisa_login
def ponto(i):
    r = [p for p in todos_pontos() if p["id"] == i]
    if not r: abort(404)
    ts = q("SELECT * FROM testes WHERE ponto_id=%s ORDER BY id DESC", (i,))
    meds = {}
    for m in q("SELECT m.* FROM medicoes m JOIN testes t ON t.id=m.teste_id WHERE t.ponto_id=%s ORDER BY m.id", (i,)): meds.setdefault(m["teste_id"], []).append(m)
    return render_template("ponto.html", p=r[0], ts=ts, meds=meds, **listas_form(), a={})

def conflito(f, pid):
    cod = nz(f.get("codigo"))
    if q("SELECT 1 FROM pontos WHERE codigo=%s AND id<>%s", (cod, pid)): return "Já existe um ponto com esse código."
    for eq, po, nome in (("patch_panel_id", "porta_pp", "patch panel"), ("switch_id", "porta_sw", "switch")):
        e, p = ni(f.get(eq)), ni(f.get(po))
        if bool(e) != bool(p): return "Informe o %s e a porta juntos." % nome
        if e:
            tipo = "Patch panel" if eq == "patch_panel_id" else "Switch"
            r = q("SELECT tipo,qtd_portas,nome FROM equipamentos WHERE id=%s", (e,))
            if not r or r[0]["tipo"] != tipo: return "Selecione um equipamento do tipo %s." % tipo
            if p < 1 or (r[0]["qtd_portas"] and p > r[0]["qtd_portas"]): return "A porta %d não existe em %s (%s portas)." % (p, r[0]["nome"], r[0]["qtd_portas"] or "?")
            o = q("SELECT codigo FROM pontos WHERE %s=%%s AND %s=%%s AND id<>%%s" % (eq, po), (e, p, pid))
            if o: return "A porta %d de %s já está em uso pelo ponto %s." % (p, r[0]["nome"], o[0]["codigo"])
    m = ni(f.get("maquina_id"))
    if m:
        r = q("SELECT tipo FROM equipamentos WHERE id=%s", (m,))
        if not r or r[0]["tipo"] not in MAQ: return "A máquina precisa ser um notebook ou PC."
        o = q("SELECT codigo FROM pontos WHERE maquina_id=%s AND id<>%s", (m, pid))
        if o: return "Essa máquina já está ligada ao ponto %s." % o[0]["codigo"]
    return None

@app.post("/pontos/salvar")
@precisa_login
def ponto_salvar():
    f, c = request.form, cfg(); pid = ni(f.get("id")) or 0
    if not (nz(f.get("codigo")) and ni(f.get("sala_id"))):
        flash("Informe o código e a sala.", "erro"); return volta("pontos")
    er = conflito(f, pid)
    if er:
        flash(er, "erro"); return volta("pontos")
    v = (nz(f["codigo"]), ni(f["sala_id"]), nz(f.get("localizacao")), ni(f.get("categoria_ponto_id")), ni(f.get("patch_panel_id")), ni(f.get("porta_pp")), ni(f.get("switch_id")), ni(f.get("porta_sw")),
         ni(f.get("categoria_id")), nf(f.get("comprimento_m")), ni(f.get("maquina_id")), nz(f.get("status")) or st_nome(c["status_ponto"], 0), nz(f.get("observacao")))
    try:
        if pid: run("UPDATE pontos SET codigo=%s,sala_id=%s,localizacao=%s,categoria_ponto_id=%s,patch_panel_id=%s,porta_pp=%s,switch_id=%s,porta_sw=%s,categoria_id=%s,comprimento_m=%s,maquina_id=%s,status=%s,observacao=%s WHERE id=%s", v + (pid,))
        else: run("INSERT INTO pontos(codigo,sala_id,localizacao,categoria_ponto_id,patch_panel_id,porta_pp,switch_id,porta_sw,categoria_id,comprimento_m,maquina_id,status,observacao,criado_em) VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)", v + (agora(),))
        flash("Ponto salvo.", "ok")
    except ERR: flash("Não foi possível salvar: algum dado já está em uso.", "erro")
    return volta("pontos")

@app.post("/pontos/<int:i>/excluir")
@precisa_login
def ponto_excluir(i):
    run("DELETE FROM pontos WHERE id=%s", (i,)); flash("Ponto excluído (testes também).", "ok")
    return redirect(url_for("pontos"))

# ---------------------------------------------------------------- testes
PARAMS_ALL = list(PARAM_INFO)

def limites_map():
    d = {}
    for l in q("SELECT * FROM limites"): d.setdefault(l["categoria_id"], {})[l["parametro"]] = l
    return d

@app.route("/testes")
@precisa_login
def testes():
    a = request.args
    rows = q("""SELECT t.*, p.codigo, p.categoria_id, s.nome AS sala, cc.nome AS cat FROM testes t JOIN pontos p ON p.id=t.ponto_id JOIN salas s ON s.id=p.sala_id
                LEFT JOIN categorias_cabo cc ON cc.id=p.categoria_id ORDER BY t.id DESC""")
    kp = dict(total=len(rows), pass_=sum(r["resultado"] == "PASS" for r in rows), fail=sum(r["resultado"] == "FAIL" for r in rows))
    kp["taxa"] = round(100 * kp["pass_"] / kp["total"]) if kp["total"] else 0
    if a.get("res") in ("PASS", "FAIL"): rows = [r for r in rows if r["resultado"] == a["res"]]
    if ni(a.get("ponto")): rows = [r for r in rows if r["ponto_id"] == ni(a["ponto"])]
    if a.get("tec"): rows = [r for r in rows if (r["tecnico"] or "") == a["tec"]]
    if a.get("de"): rows = [r for r in rows if r["criado_em"][:10] >= a["de"]]
    if a.get("ate"): rows = [r for r in rows if r["criado_em"][:10] <= a["ate"]]
    qs = a.get("q", "").strip().lower()
    if qs: rows = [r for r in rows if qs in (" ".join(str(r.get(k) or "") for k in ("codigo", "sala", "tecnico", "observacao"))).lower()]
    meds = {}
    for m in q("SELECT * FROM medicoes ORDER BY id"): meds.setdefault(m["teste_id"], []).append(m)
    tecs = sorted({r["tecnico"] for r in q("SELECT tecnico FROM testes") if r["tecnico"]} | set(cfg()["tecnicos"]))
    pts = [dict(id=p["id"], codigo=p["codigo"], sala=p["sala"], categoria_id=p["categoria_id"], cat=p["cat"]) for p in todos_pontos()]
    return render_template("testes.html", rows=rows, kp=kp, a=a, meds=meds, tecs=tecs, pts=pts, lims=limites_map(), params=PARAMS_ALL, info=PARAM_INFO, normas=NORMAS, abrir=ni(a.get("novo")))

@app.post("/testes/salvar")
@precisa_login
def teste_salvar():
    f, c = request.form, cfg(); pid = ni(f.get("ponto_id"))
    r = q("SELECT * FROM pontos WHERE id=%s", (pid,)) if pid else []
    if not r:
        flash("Escolha o ponto testado.", "erro"); return volta("testes")
    p = r[0]
    for campo, nome in (("tecnico", "o responsável"), ("observacao", "a observação")):
        if campo in c["obrig"] and not nz(f.get(campo)):
            flash("Informe %s." % nome, "erro"); return volta("testes")
    lims = limites_map().get(p["categoria_id"], {}) if p["categoria_id"] else {}
    meds, erros = [], []
    for i, par in enumerate(PARAMS_ALL):
        tipo, un, _ = PARAM_INFO[par]
        if par == "Mapa de fios":
            raw = f.get("m%d" % i)
            if raw not in ("ok", "falha"): continue
            meds.append((par, 1.0 if raw == "ok" else 0.0, 1.0, "min", "", "PASS" if raw == "ok" else "FAIL")); continue
        raw = nz(f.get("m%d" % i))
        if raw is None: continue
        val = nf(raw)
        if val is None: erros.append("Valor inválido em %s." % par); continue
        l = lims.get(par)
        if not l: erros.append("Sem limite de %s para a categoria deste ponto (Configurações › Testes)." % par); continue
        ok = val <= l["limite"] if l["tipo"] == "max" else val >= l["limite"]
        meds.append((par, val, l["limite"], l["tipo"], l["unidade"] or un, "PASS" if ok else "FAIL"))
    if not p["categoria_id"] and meds and any(m[0] != "Mapa de fios" for m in meds): erros.append("Esse ponto não tem categoria de cabo definida.")
    if erros or not meds:
        flash(" ".join(erros) or "Informe ao menos uma medição.", "erro"); return volta("testes", novo=pid)
    res = "PASS" if all(m[5] == "PASS" for m in meds) else "FAIL"
    try:
        tid = ins("INSERT INTO testes(ponto_id,norma,tecnico,observacao,resultado,criado_em) VALUES(%s,%s,%s,%s,%s,%s)", (pid, nz(f.get("norma")) or c["norma"], nz(f.get("tecnico")), nz(f.get("observacao")), res, agora()))
        for m in meds: ex("INSERT INTO medicoes(teste_id,parametro,valor,limite,tipo,unidade,resultado) VALUES(%s,%s,%s,%s,%s,%s,%s)", (tid,) + m)
        conn().commit()
    except Exception:
        conn().rollback(); raise
    flash("Teste registrado: %s." % ("APROVADO (PASS)" if res == "PASS" else "REPROVADO (FAIL)"), "ok" if res == "PASS" else "erro")
    return volta("testes")

@app.post("/testes/<int:i>/excluir")
@precisa_login
def teste_excluir(i):
    run("DELETE FROM testes WHERE id=%s", (i,)); flash("Teste excluído.", "ok")
    return volta("testes")

# ---------------------------------------------------------------- etiquetas
@app.route("/etiquetas")
@precisa_login
def etiquetas():
    a = request.args; rows = filtra_pontos(todos_pontos(), a)
    return render_template("etiquetas.html", rows=rows, a=a, salas_l=q("SELECT id,nome FROM salas ORDER BY nome"))

@app.route("/etiquetas/imprimir")
@precisa_login
def etiquetas_imprimir():
    c = cfg(); ids = {ni(i) for i in request.args.getlist("id")}
    rows = [p for p in todos_pontos() if p["id"] in ids]
    ms = c["eti_modelos"] or DEF["eti_modelos"]
    i = ni(request.args.get("m")); i = i if i is not None and 0 <= i < len(ms) else min(c["eti_modelo"], len(ms) - 1)
    return render_template("etiqueta_print.html", rows=rows, m=ms[i], a4="A4" in ms[i]["nome"].upper())

# ---------------------------------------------------------------- topologia
@app.route("/topologia")
@precisa_login
def topologia():
    sala_id = ni(request.args.get("sala")); pts = [p for p in todos_pontos() if not sala_id or p["sala_id"] == sala_id]
    eqs = q("SELECT id,nome,tipo,sala_id FROM equipamentos WHERE tipo IN ('Switch','Patch panel') ORDER BY nome")
    usados = {p["switch_id"] for p in pts} | {p["patch_panel_id"] for p in pts}
    eqs = [e for e in eqs if e["id"] in usados or not sala_id or e["sala_id"] == sala_id]
    sws, pps = [e for e in eqs if e["tipo"] == "Switch"], [e for e in eqs if e["tipo"] == "Patch panel"]
    H, GAP = 46, 14; X = dict(sw=30, pp=360, pt=690); W = 160
    pos = {}
    for k, col in (("sw", sws), ("pp", pps)):
        for n, e in enumerate(col): pos[(k, e["id"])] = (X[k], 50 + n * (H + GAP))
    for n, p in enumerate(pts): pos[("pt", p["id"])] = (X["pt"], 50 + n * (H + GAP))
    edges, cont = [], Counter()
    for p in pts:
        s, pp, me = ("sw", p["switch_id"]), ("pp", p["patch_panel_id"]), ("pt", p["id"])
        if p["switch_id"] and p["patch_panel_id"]:
            cont[(s, pp)] += 1
            edges.append(dict(a=pp, b=me, cor=p["ultimo"]))
        elif p["patch_panel_id"]: edges.append(dict(a=pp, b=me, cor=p["ultimo"]))
        elif p["switch_id"]: edges.append(dict(a=s, b=me, cor=p["ultimo"]))
    for (s, pp), n in cont.items(): edges.append(dict(a=s, b=pp, cor=None, n=n))
    for e in edges:
        x1, y1 = pos[e["a"]]; x2, y2 = pos[e["b"]]
        e["d"] = "M%d,%d C%d,%d %d,%d %d,%d" % (x1 + W, y1 + H // 2, x1 + W + 90, y1 + H // 2, x2 - 90, y2 + H // 2, x2, y2 + H // 2)
        e["mx"], e["my"] = (x1 + W + x2) // 2, (y1 + y2) // 2 + H // 2
    n = max(len(sws), len(pps), len(pts), 1)
    return render_template("topologia.html", sws=sws, pps=pps, pts=pts, pos=pos, edges=edges, H=H, W=W, X=X, alt=60 + n * (H + GAP), a=request.args, salas_l=q("SELECT id,nome FROM salas ORDER BY nome"))

# ---------------------------------------------------------------- relatórios
@app.route("/relatorios")
@precisa_login
def relatorios():
    pts, eqs, ts = todos_pontos(), listar_equip(), q("SELECT * FROM testes ORDER BY id DESC")
    por_sala = []
    for s in q("SELECT id,nome FROM salas ORDER BY nome"):
        m = [p for p in pts if p["sala_id"] == s["id"]]
        por_sala.append(dict(nome=s["nome"], total=len(m), ok=sum(p["ultimo"] == "PASS" for p in m), fail=sum(p["ultimo"] == "FAIL" for p in m), sem=sum(p["ultimo"] is None for p in m), eq=sum(e["sala_id"] == s["id"] for e in eqs)))
    por_tipo = Counter(e["tipo"] for e in eqs).most_common()
    hoje = datetime.utcnow().date(); dias = []
    for d in range(13, -1, -1):
        dia = (hoje - timedelta(days=d)).isoformat(); m = [t for t in ts if t["criado_em"][:10] == dia]
        dias.append(dict(dia=dia[8:] + "/" + dia[5:7], ok=sum(t["resultado"] == "PASS" for t in m), fail=sum(t["resultado"] == "FAIL" for t in m)))
    tot = dict(pontos=len(pts), ok=sum(p["ultimo"] == "PASS" for p in pts), fail=sum(p["ultimo"] == "FAIL" for p in pts), sem=sum(p["ultimo"] is None for p in pts), eq=len(eqs), salas=len(por_sala), testes=len(ts),
               cobertura=round(100 * sum(p["ultimo"] is not None for p in pts) / len(pts)) if pts else 0, aprov=round(100 * sum(p["ultimo"] == "PASS" for p in pts) / max(1, sum(p["ultimo"] is not None for p in pts))))
    cab = Counter(p["cat"] or "Sem categoria" for p in pts).most_common()
    falhas = [p for p in pts if p["ultimo"] == "FAIL"]
    return render_template("relatorios.html", tot=tot, por_sala=por_sala, por_tipo=por_tipo, dias=dias, maxdia=max([d["ok"] + d["fail"] for d in dias] + [1]), cab=cab, falhas=falhas)

# ---------------------------------------------------------------- exportação / importação
COLS = {"salas": "id nome andar responsavel descricao criado_em", "categorias_cabo": "id nome cor comp_max", "categorias_ponto": "id nome icone cor", "faixas": "id sala_id vlan faixa_ip",
        "equipamentos": "id nome tipo sala_id rack_id fabricante modelo numero_serie ip qtd_portas status patrimonio garantia_ate extras observacao criado_em",
        "pontos": "id codigo sala_id localizacao categoria_ponto_id patch_panel_id porta_pp switch_id porta_sw categoria_id comprimento_m maquina_id status observacao criado_em",
        "limites": "id categoria_id parametro tipo limite unidade", "testes": "id ponto_id norma tecnico observacao resultado criado_em", "medicoes": "id teste_id parametro valor limite tipo unidade resultado"}
COLS = {k: v.split() for k, v in COLS.items()}
APAGAR = ["medicoes", "testes", "pontos", "limites", "faixas", "equipamentos", "categorias_ponto", "categorias_cabo", "salas"]

def tabela(nome):
    if nome == "salas": return ["Nome", "Andar", "Responsável", "Descrição"], [[r["nome"], r["andar"], r["responsavel"], r["descricao"]] for r in q("SELECT * FROM salas ORDER BY nome")]
    if nome == "equipamentos":
        return (["Nome", "Tipo", "Sala", "Rack", "Fabricante", "Modelo", "Nº de série", "IP", "Portas", "Status", "Patrimônio", "Garantia até", "Observação"],
                [[r["nome"], r["tipo"], r["sala"], r["rack"], r["fabricante"], r["modelo"], r["numero_serie"], r["ip"], r["qtd_portas"], r["status"], r["patrimonio"], r["garantia_ate"], r["observacao"]] for r in listar_equip()])
    if nome == "pontos":
        return (["Código", "Sala", "Localização", "Tipo", "Patch panel", "Porta PP", "Switch", "Porta SW", "Categoria", "Comprimento (m)", "Máquina", "Status", "Último teste"],
                [[r["codigo"], r["sala"], r["localizacao"], r["tipo_nome"], r["pp_nome"], r["porta_pp"], r["sw_nome"], r["porta_sw"], r["cat"], r["comprimento_m"], r["maquina"], r["status"], r["ultimo"]] for r in todos_pontos()])
    if nome == "testes":
        agg = "STRING_AGG" if PG else "GROUP_CONCAT"
        sql = ("SELECT t.*, p.codigo, s.nome AS sala, (SELECT " + agg + "(m.parametro || ': ' || m.valor || ' ' || COALESCE(m.unidade,'') || ' (' || m.resultado || ')', ' | ') "
               "FROM medicoes m WHERE m.teste_id=t.id) AS med FROM testes t JOIN pontos p ON p.id=t.ponto_id JOIN salas s ON s.id=p.sala_id ORDER BY t.id")
        return (["Ponto", "Sala", "Data", "Responsável", "Norma", "Resultado", "Medições", "Observação"],
                [[r["codigo"], r["sala"], r["criado_em"], r["tecnico"], r["norma"], r["resultado"], r["med"], r["observacao"]] for r in q(sql)])
    abort(404)

@app.route("/exportar/<nome>.csv")
@precisa_login
def exportar_csv(nome):
    cab, linhas = tabela(nome); b = io.StringIO(); w = csv.writer(b, delimiter=";"); w.writerow(cab)
    for l in linhas: w.writerow(["" if v is None else v for v in l])
    return Response("﻿" + b.getvalue(), mimetype="text/csv", headers={"Content-Disposition": "attachment; filename=orgeduc_%s.csv" % nome})

@app.route("/exportar.xlsx")
@precisa_login
def exportar_xlsx():
    if not openpyxl: abort(404)
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    for nome, titulo in (("salas", "Salas"), ("equipamentos", "Equipamentos"), ("pontos", "Pontos"), ("testes", "Testes")):
        cab, linhas = tabela(nome); ws = wb.create_sheet(titulo); ws.append(cab)
        for c in ws[1]: c.font = openpyxl.styles.Font(bold=True); c.fill = openpyxl.styles.PatternFill("solid", fgColor="F6DD8A")
        for l in linhas: ws.append(["" if v is None else v for v in l])
        for col in ws.columns: ws.column_dimensions[col[0].column_letter].width = min(40, max(10, max(len(str(c.value or "")) for c in col) + 2))
        ws.freeze_panes = "A2"
    b = io.BytesIO(); wb.save(b)
    return Response(b.getvalue(), mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": "attachment; filename=orgeduc.xlsx"})

def backup_dados():
    d = {"versao": VERSAO, "gerado_em": agora(), "config": {r["chave"]: r["valor"] for r in q("SELECT * FROM config")}}
    for t in ORDEM: d[t] = q("SELECT %s FROM %s ORDER BY id" % (", ".join(COLS[t]), t))
    return d

@app.route("/backup.json")
@precisa_login
def backup_json():
    return Response(json.dumps(backup_dados(), ensure_ascii=False, indent=1), mimetype="application/json", headers={"Content-Disposition": "attachment; filename=orgeduc_backup_%s.json" % date.today().isoformat()})

def reset_seq():
    if PG:
        for t in ORDEM: ex("SELECT setval(pg_get_serial_sequence('%s','id'), COALESCE((SELECT MAX(id) FROM %s),0)+1, false)" % (t, t))

def apagar_tudo():
    ex("UPDATE equipamentos SET rack_id=NULL")
    for t in APAGAR: ex("DELETE FROM %s" % t)

def restaurar(d):
    apagar_tudo()
    for t in ORDEM:
        cols = COLS[t]
        for r in d.get(t, []):
            v = {k: r.get(k) for k in cols}
            if t == "equipamentos": v["rack_id"] = None
            ex("INSERT INTO %s(%s) VALUES(%s)" % (t, ",".join(cols), ",".join(["%s"] * len(cols))), [v[k] for k in cols])
    for r in d.get("equipamentos", []):
        if r.get("rack_id"): ex("UPDATE equipamentos SET rack_id=%s WHERE id=%s", (r["rack_id"], r["id"]))
    for k, v in (d.get("config") or {}).items():
        if k in DEF: ex("INSERT INTO config(chave,valor) VALUES(%s,%s) ON CONFLICT(chave) DO UPDATE SET valor=excluded.valor", (k, v))
    reset_seq()

def importar_pontos(texto):
    texto = texto.lstrip("﻿"); sep = ";" if texto.split("\n")[0].count(";") >= texto.split("\n")[0].count(",") else ","
    ok, erros = 0, []
    eq = {e["nome"].lower(): e for e in q("SELECT id,nome,tipo FROM equipamentos")}
    cab = {r["nome"].lower(): r["id"] for r in q("SELECT id,nome FROM categorias_cabo")}
    tp = {r["nome"].lower(): r["id"] for r in q("SELECT id,nome FROM categorias_ponto")}
    for n, l in enumerate(csv.DictReader(io.StringIO(texto), delimiter=sep), start=2):
        l = {(k or "").strip().lower().replace(" ", "_"): (v or "").strip() for k, v in l.items()}
        try:
            cod = l.get("codigo") or l.get("código")
            if not cod: raise ValueError("sem código")
            sala = l.get("sala")
            if not sala: raise ValueError("sem sala")
            r = q("SELECT id FROM salas WHERE LOWER(nome)=LOWER(%s)", (sala,))
            sid = r[0]["id"] if r else ins("INSERT INTO salas(nome,criado_em) VALUES(%s,%s)", (sala, agora()))
            def pega(chave, tipo):
                n_ = l.get(chave)
                if not n_: return None
                e = eq.get(n_.lower())
                if not e or e["tipo"] != tipo and not (tipo == "maq" and e["tipo"] in MAQ): raise ValueError("%s '%s' não encontrado" % (chave, n_))
                return e["id"]
            pp, sw, mq = pega("patch_panel", "Patch panel"), pega("switch", "Switch"), pega("maquina", "maq")
            cid = cab.get(l.get("categoria", "").lower()); tid = tp.get(l.get("tipo", "").lower())
            v = (sid, l.get("localizacao") or None, tid, pp, ni(l.get("porta_pp")), sw, ni(l.get("porta_sw")), cid, nf(l.get("comprimento_m")), mq, l.get("status") or st_nome(cfg()["status_ponto"], 0))
            if q("SELECT 1 FROM pontos WHERE codigo=%s", (cod,)):
                ex("UPDATE pontos SET sala_id=%s,localizacao=%s,categoria_ponto_id=%s,patch_panel_id=%s,porta_pp=%s,switch_id=%s,porta_sw=%s,categoria_id=%s,comprimento_m=%s,maquina_id=%s,status=%s WHERE codigo=%s", v + (cod,))
            else:
                ex("INSERT INTO pontos(sala_id,localizacao,categoria_ponto_id,patch_panel_id,porta_pp,switch_id,porta_sw,categoria_id,comprimento_m,maquina_id,status,codigo,criado_em) VALUES(%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)", v + (cod, agora()))
            conn().commit(); ok += 1
        except (ValueError, *ERR) as e:
            conn().rollback(); erros.append("linha %d: %s" % (n, e))
    return ok, erros

# ---------------------------------------------------------------- notificações e busca
def notificacoes():
    c = cfg(); n = []
    if not usuario(): return n
    if c["not_falhas"] and st_nome(c["status_equip"], 2):
        for e in q("SELECT e.nome, s.nome AS sala FROM equipamentos e JOIN salas s ON s.id=e.sala_id WHERE e.status=%s", (st_nome(c["status_equip"], 2),)):
            n.append(dict(t="Equipamento com falha", d="%s · %s" % (e["nome"], e["sala"]), u=url_for("equipamentos", q=e["nome"]), nv="bad"))
    pts = todos_pontos()
    if c["not_reprovados"]:
        for p in pts:
            if p["ultimo"] == "FAIL": n.append(dict(t="Ponto reprovado", d="%s · %s" % (p["codigo"], p["sala"]), u=url_for("ponto", i=p["id"]), nv="bad"))
    if c["not_garantia"]:
        lim = (date.today() + timedelta(days=int(c["garantia_dias"] or 30))).isoformat(); hj = date.today().isoformat()
        for e in q("SELECT nome, garantia_ate FROM equipamentos WHERE garantia_ate IS NOT NULL AND garantia_ate<>''"):
            if hj <= e["garantia_ate"] <= lim: n.append(dict(t="Garantia vencendo", d="%s · até %s" % (e["nome"], f_dia(e["garantia_ate"])), u=url_for("equipamentos", q=e["nome"]), nv="warn"))
    if c["not_semteste"]:
        corte = datetime.utcnow() - timedelta(days=int(c["not_semteste_dias"] or 30))
        for p in pts:
            d = parse_ts(p["criado_em"])
            if p["ultimo"] is None and d and d < corte: n.append(dict(t="Ponto sem teste", d="%s · %s" % (p["codigo"], p["sala"]), u=url_for("ponto", i=p["id"]), nv="warn"))
    return n[:40]

@app.route("/busca")
@precisa_login
def busca():
    t = request.args.get("q", "").strip(); low = t.lower(); r = dict(salas=[], pontos=[], equips=[])
    if t:
        r["salas"] = [s for s in q("SELECT * FROM salas ORDER BY nome") if low in " ".join(str(s.get(k) or "") for k in ("nome", "andar", "responsavel", "descricao")).lower()]
        r["pontos"] = filtra_pontos(todos_pontos(), {"q": t})
        r["equips"] = [e for e in listar_equip() if low in " ".join(str(e.get(k) or "") for k in ("nome", "tipo", "modelo", "numero_serie", "ip", "fabricante", "patrimonio", "sala")).lower()]
    return render_template("busca.html", t=t, r=r, total=sum(len(v) for v in r.values()))

# ---------------------------------------------------------------- configurações
ABAS = [("geral", "Geral"), ("rede", "Rede"), ("etiquetas", "Etiquetas"), ("equipamentos", "Equipamentos"), ("testes", "Testes"), ("notificacoes", "Notificações"),
        ("aparencia", "Aparência"), ("dados", "Dados"), ("conta", "Conta"), ("usuarios", "Usuários"), ("sobre", "Sobre")]
ABAS_USUARIO = {"aparencia", "conta", "sobre"}

@app.route("/config")
@precisa_login
def config():
    aba = request.args.get("aba", "geral" if eh_admin() else "aparencia")
    if aba not in dict(ABAS) or (not eh_admin() and aba not in ABAS_USUARIO): aba = "aparencia"
    d = dict(aba=aba, abas=[a for a in ABAS if eh_admin() or a[0] in ABAS_USUARIO], normas=NORMAS, fusos=FUSOS, icones=ICONES, params=PARAMS_ALL, info=PARAM_INFO)
    if aba == "rede":
        d.update(cabos=q("SELECT * FROM categorias_cabo ORDER BY nome"), tipos_p=q("SELECT * FROM categorias_ponto ORDER BY nome"), salas_l=q("SELECT id,nome FROM salas ORDER BY nome"),
                 faixas=q("SELECT f.*, s.nome AS sala FROM faixas f JOIN salas s ON s.id=f.sala_id ORDER BY s.nome, f.id"))
    if aba == "testes": d.update(cabos=q("SELECT * FROM categorias_cabo ORDER BY nome"), lims=limites_map())
    if aba == "usuarios": d.update(users=q("SELECT id,nome,email,papel,criado_em FROM usuarios ORDER BY papel, nome"))
    if aba == "dados": d.update(cont={t: q("SELECT COUNT(*) n FROM %s" % t)[0]["n"] for t in ("salas", "equipamentos", "pontos", "testes")})
    if aba == "etiquetas": d.update(sug=sugestoes())
    return render_template("config.html", **d)

def cor_ok(v): return v if v and re.fullmatch(r"#[0-9a-fA-F]{6}", v) else "#6b7280"

def renomeia(tabela_, antigos, novos):
    for o, n in zip(antigos, novos):
        if o["nome"] != n["nome"]: ex("UPDATE %s SET status=%%s WHERE status=%%s" % tabela_, (n["nome"], o["nome"]))

@app.post("/config/<aba>")
@precisa_login
def config_salvar(aba):
    f, c = request.form, cfg(); ac = f.get("acao", "")
    def ok(t="Configuração salva."): flash(t, "ok")
    def erro(t): flash(t, "erro")
    try:
        if aba == "geral":
            for k in ("instituicao", "responsavel", "endereco"): setcfg(k, (f.get(k) or "").strip())
            if f.get("fuso") in FUSOS: setcfg("fuso", f["fuso"])
            if f.get("fmt_data") in ("dd/mm/aaaa", "mm/dd/aaaa", "aaaa-mm-dd"): setcfg("fmt_data", f["fmt_data"])
            if f.get("fmt_hora") in ("24", "12"): setcfg("fmt_hora", f["fmt_hora"])
            arq = request.files.get("logo")
            if f.get("remover_logo"): setcfg("logo", "")
            elif arq and arq.filename:
                dados = arq.read()
                tipos = {"image/png", "image/jpeg", "image/webp", "image/gif", "image/svg+xml"}
                if arq.mimetype not in tipos or len(dados) > 400 * 1024: return erro("Logo inválido: use PNG, JPG, WEBP, GIF ou SVG de até 400 KB.") or redirect(url_for("config", aba=aba))
                import base64
                setcfg("logo", "data:%s;base64,%s" % (arq.mimetype, base64.b64encode(dados).decode()))
            ok()
        elif aba == "rede":
            if ac == "cabo_salvar":
                nome = nz(f.get("nome")); v = (nome, cor_ok(f.get("cor")), nf(f.get("comp_max")))
                if not nome: return erro("Informe o nome da categoria.") or redirect(url_for("config", aba=aba))
                if f.get("id"): run("UPDATE categorias_cabo SET nome=%s,cor=%s,comp_max=%s WHERE id=%s", v + (ni(f["id"]),))
                else: run("INSERT INTO categorias_cabo(nome,cor,comp_max) VALUES(%s,%s,%s)", v)
                ok("Categoria de cabo salva.")
            elif ac == "cabo_excluir":
                try: run("DELETE FROM categorias_cabo WHERE id=%s", (ni(f.get("id")),)); ok("Categoria excluída.")
                except ERR: erro("Há pontos usando essa categoria.")
            elif ac == "ptcat_salvar":
                nome = nz(f.get("nome"))
                if not nome: return erro("Informe o nome.") or redirect(url_for("config", aba=aba))
                v = (nome, f.get("icone") if f.get("icone") in ICONES else "Outro", cor_ok(f.get("cor")))
                if f.get("id"): run("UPDATE categorias_ponto SET nome=%s,icone=%s,cor=%s WHERE id=%s", v + (ni(f["id"]),))
                else: run("INSERT INTO categorias_ponto(nome,icone,cor) VALUES(%s,%s,%s)", v)
                ok("Categoria de ponto salva.")
            elif ac == "ptcat_excluir":
                run("UPDATE pontos SET categoria_ponto_id=NULL WHERE categoria_ponto_id=%s", (ni(f.get("id")),)); run("DELETE FROM categorias_ponto WHERE id=%s", (ni(f.get("id")),)); ok("Categoria excluída.")
            elif ac == "status":
                for chave, pre, tab in (("status_ponto", "sp", "pontos"), ("status_equip", "se", "equipamentos")):
                    novos = [dict(nome=n.strip(), cor=cor_ok(cr)) for n, cr in zip(f.getlist(pre + "_nome"), f.getlist(pre + "_cor")) if n.strip()]
                    if novos:
                        renomeia(tab, c[chave], novos); setcfg(chave, novos)
                conn().commit(); ok("Status atualizados.")
            elif ac == "faixa_salvar":
                if not ni(f.get("sala_id")): return erro("Escolha a sala.") or redirect(url_for("config", aba=aba))
                run("INSERT INTO faixas(sala_id,vlan,faixa_ip) VALUES(%s,%s,%s)", (ni(f["sala_id"]), nz(f.get("vlan")), nz(f.get("faixa_ip")))); ok("Faixa adicionada.")
            elif ac == "faixa_excluir": run("DELETE FROM faixas WHERE id=%s", (ni(f.get("id")),)); ok("Faixa removida.")
            elif ac == "portas":
                setcfg("pp_portas", ni(f.get("pp_portas")) or 24); setcfg("sw_portas", ni(f.get("sw_portas")) or 24); ok()
        elif aba == "etiquetas":
            setcfg("eti_prefixo", (f.get("eti_prefixo") or "PT-").strip())
            if f.get("nom_formato") in ("1", "01", "001"): setcfg("nom_formato", f["nom_formato"])
            for k in ("nom_pp", "nom_sw", "nom_rack", "nom_sala"): setcfg(k, (f.get(k) or DEF[k]).strip())
            mods = [dict(nome=n.strip(), larg=nf(l) or 50, alt=nf(h) or 20) for n, l, h in zip(f.getlist("m_nome"), f.getlist("m_larg"), f.getlist("m_alt")) if n.strip()]
            if mods: setcfg("eti_modelos", mods)
            for k in ("eti_nome", "eti_pp", "eti_sw", "eti_logo"): setcfg(k, bool(f.get(k)))
            setcfg("eti_fonte", min(30, max(5, nf(f.get("eti_fonte")) or 9))); setcfg("eti_margem", min(10, max(0, nf(f.get("eti_margem")) or 1)))
            setcfg("eti_modelo", max(0, min((ni(f.get("eti_modelo")) or 0), len(mods or c["eti_modelos"]) - 1))); ok()
        elif aba == "equipamentos":
            setcfg("tipos_extra", lista_txt(f.get("tipos_extra"))); setcfg("fabricantes", lista_txt(f.get("fabricantes"))); setcfg("campos_extras", lista_txt(f.get("campos_extras")))
            setcfg("garantia_dias", min(365, max(1, ni(f.get("garantia_dias")) or 30))); ok()
        elif aba == "testes":
            if ac == "limites":
                for cab in q("SELECT id FROM categorias_cabo"):
                    for i, par in enumerate(PARAMS_ALL):
                        if par == "Mapa de fios": continue
                        v = nf(f.get("l_%d_%d" % (cab["id"], i))); tipo, un, _ = PARAM_INFO[par]
                        if v is None: ex("DELETE FROM limites WHERE categoria_id=%s AND parametro=%s", (cab["id"], par))
                        else: ex("INSERT INTO limites(categoria_id,parametro,tipo,limite,unidade) VALUES(%s,%s,%s,%s,%s) ON CONFLICT(categoria_id,parametro) DO UPDATE SET limite=excluded.limite", (cab["id"], par, tipo, v, un))
                conn().commit(); ok("Limites de aprovação atualizados.")
            else:
                setcfg("norma", f.get("norma") if f.get("norma") in NORMAS else NORMAS[0]); setcfg("obrig", [k for k in ("tecnico", "observacao") if f.get("ob_" + k)]); setcfg("tecnicos", lista_txt(f.get("tecnicos"))); ok()
        elif aba == "notificacoes":
            for k in ("not_falhas", "not_reprovados", "not_garantia", "not_semteste", "not_silenciar"): setcfg(k, bool(f.get(k)))
            setcfg("not_semteste_dias", min(365, max(1, ni(f.get("not_semteste_dias")) or 30))); ok()
        elif aba == "dados":
            if ac == "importar":
                arq = request.files.get("arquivo")
                if not arq or not arq.filename: return erro("Escolha um arquivo CSV.") or redirect(url_for("config", aba=aba))
                bruto = arq.read()
                try: texto = bruto.decode("utf-8-sig")
                except UnicodeDecodeError: texto = bruto.decode("latin-1")
                n, errs = importar_pontos(texto)
                flash("%d ponto(s) importado(s)." % n + ((" Problemas: " + "; ".join(errs[:5]) + ("…" if len(errs) > 5 else "")) if errs else ""), "ok" if n and not errs else "erro")
            elif ac == "restaurar":
                arq = request.files.get("arquivo")
                try: d = json.loads(arq.read().decode("utf-8")) if arq and arq.filename else None
                except ValueError: d = None
                if not isinstance(d, dict) or "salas" not in d: return erro("Arquivo de backup inválido.") or redirect(url_for("config", aba=aba))
                try: restaurar(d); conn().commit(); g.pop("cfg", None); ok("Backup restaurado.")
                except Exception as e:
                    conn().rollback(); erro("Falha ao restaurar (nada foi alterado): %s" % e)
            elif ac == "apagar":
                if f.get("confirma", "").strip() != "EXCLUIR TUDO": return erro("Digite exatamente EXCLUIR TUDO para confirmar.") or redirect(url_for("config", aba=aba))
                apagar_tudo(); conn().commit(); ok("Todos os dados foram excluídos (usuários e configurações foram mantidos).")
        elif aba == "usuarios":
            eu = usuario()
            if ac == "criar":
                try: criar_usuario(f.get("nome", ""), f.get("email", ""), f.get("senha", ""), f.get("papel") if f.get("papel") in ("admin", "usuario") else "usuario"); ok("Usuário criado.")
                except ValueError as e: erro(str(e))
            else:
                alvo = ni(f.get("id")); r = q("SELECT * FROM usuarios WHERE id=%s", (alvo,))
                admins = q("SELECT COUNT(*) n FROM usuarios WHERE papel='admin'")[0]["n"]
                if not r: erro("Usuário não encontrado.")
                elif ac == "papel":
                    novo = f.get("papel")
                    if novo not in ("admin", "usuario"): erro("Papel inválido.")
                    elif r[0]["papel"] == "admin" and novo == "usuario" and admins <= 1: erro("Precisa existir pelo menos um administrador.")
                    else: run("UPDATE usuarios SET papel=%s WHERE id=%s", (novo, alvo)); ok("%s agora é %s." % (r[0]["nome"], "administrador" if novo == "admin" else "usuário comum"))
                elif ac == "excluir":
                    if alvo == eu["id"]: erro("Você não pode excluir a própria conta.")
                    elif r[0]["papel"] == "admin" and admins <= 1: erro("Precisa existir pelo menos um administrador.")
                    else: run("DELETE FROM usuarios WHERE id=%s", (alvo,)); ok("Usuário excluído.")
                elif ac == "senha":
                    if len(f.get("senha", "")) < 8: erro("A senha precisa ter pelo menos 8 caracteres.")
                    else: run("UPDATE usuarios SET senha_hash=%s WHERE id=%s", (generate_password_hash(f["senha"]), alvo)); ok("Senha redefinida.")
        conn().commit()
    except ERR:
        conn().rollback(); erro("Já existe um registro com esse nome.")
    return redirect(url_for("config", aba=aba))

@app.post("/conta/nome")
@precisa_login
def conta_nome():
    n = nz(request.form.get("nome"))
    if n: run("UPDATE usuarios SET nome=%s WHERE id=%s", (n, usuario()["id"])); flash("Nome atualizado.", "ok")
    return redirect(url_for("config", aba="conta"))

@app.post("/conta/senha")
@precisa_login
def conta_senha():
    f = request.form; r = q("SELECT senha_hash FROM usuarios WHERE id=%s", (usuario()["id"],))[0]
    if not check_password_hash(r["senha_hash"], f.get("atual", "")): flash("Senha atual incorreta.", "erro")
    elif len(f.get("nova", "")) < 8: flash("A nova senha precisa ter pelo menos 8 caracteres.", "erro")
    elif f.get("nova") != f.get("nova2"): flash("As senhas novas não conferem.", "erro")
    else: run("UPDATE usuarios SET senha_hash=%s WHERE id=%s", (generate_password_hash(f["nova"]), usuario()["id"])); flash("Senha alterada.", "ok")
    return redirect(url_for("config", aba="conta"))

@app.route("/saude")
def saude():
    q("SELECT 1"); return "ok"

@app.errorhandler(404)
def nao_achou(_):
    return render_template("erro.html", cod=404, msg="Página não encontrada."), 404

@app.errorhandler(400)
def ruim(_):
    flash("Sessão expirada ou requisição inválida. Tente novamente.", "erro"); return redirect(request.referrer or url_for("entrar"))

init_db()
if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 5001)), debug=False)
