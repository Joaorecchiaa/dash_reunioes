"""Dashboard de Reunioes -- Board Academy.

Regras de reuniao, no-show, ligacao, escala, lead e prazo vem da biblioteca CRN
(github.com/negocios87-sketch/CRN). Este arquivo so monta a tela e as rotas.
"""
import io
import os

# ── CRN: baixada do GitHub quando o painel liga ───────────────
# A Vercel não repassa o token para o instalador do build, então a CRN não entra pelo
# requirements.txt. O painel baixa a versão atual da main (com o token, que em tempo de
# execução funciona) e carrega. Cada vez que o painel liga, pega as regras mais recentes.
# No computador, se a crn já estiver instalada (instalar.bat), usa a instalada.
def _carregar_crn():
    import importlib.util
    import shutil
    import sys
    import tarfile
    import tempfile
    if importlib.util.find_spec("crn") is not None:
        return None
    import requests
    token = (os.environ.get("CRN_GITHUB_TOKEN") or os.environ.get("GITHUB_TOKEN") or "").strip()
    if not token:
        raise RuntimeError("CRN_GITHUB_TOKEN não está nas Environment Variables da Vercel.")
    r = requests.get("https://api.github.com/repos/negocios87-sketch/CRN/tarball/main",
                     headers={"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"},
                     timeout=30)
    if r.status_code != 200:
        raise RuntimeError(f"Não consegui baixar a CRN do GitHub (HTTP {r.status_code}). Confira o CRN_GITHUB_TOKEN.")
    base = tempfile.mkdtemp(prefix="crn_")
    with tarfile.open(fileobj=io.BytesIO(r.content), mode="r:gz") as tar:
        tar.extractall(base, filter="data")
    raiz = os.path.join(base, os.listdir(base)[0])          # negocios87-sketch-CRN-<commit>
    destino = os.path.join(base, "pacote", "crn")
    shutil.copytree(os.path.join(raiz, "lib"), destino)     # mesmo mapa do pyproject da CRN
    shutil.copytree(os.path.join(raiz, "config"), os.path.join(destino, "config"))
    sys.path.insert(0, os.path.join(base, "pacote"))
    return os.path.basename(raiz).rsplit("-", 1)[-1][:7]   # commit que entrou

_COMMIT_CRN = _carregar_crn()

import crn
if _COMMIT_CRN:
    crn.versao = lambda: _COMMIT_CRN                        # carimbo mostra o commit carregado

import csv
import time
import hmac
import base64
import hashlib
import calendar
from concurrent.futures import ThreadPoolExecutor
import unicodedata
import threading
import requests
from datetime import datetime, date, timedelta
from collections import defaultdict
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode
from flask import Flask, jsonify, request, Response

# .env so existe localmente; na Vercel as variaveis vem do painel
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".env"))
except Exception:
    pass

try:
    from api.pipedrive_client import PipedriveClient
    from api.front import HTML
except ImportError:
    from pipedrive_client import PipedriveClient
    from front import HTML

from crn.base import fuso, pipedrive, fontes
from crn.base.config import campo, tipo_atividade
from crn.base.texto import cf, norm as norm_crn, responsavel_id, feita as feita_crn
from crn.regras import (m6_reunioes_sdr as m6, rc1_reunioes_closer as rc1, st1_status_reuniao as st1,
                        pr1_marcada_pelo_proprio as pr1, cv2_conversao_reuniao as cv2,
                        h1_hierarquia as h1, l3_lead_time_agendamento as l3,
                        lp1_leads_sdr as lp1, at1_ligacoes as at1, op2_fora_da_escala as op2)
from crn.regras import p1_motivo_perda as p1
from crn.regras._atividades import do_tipo, por_responsavel
try:                                    # AT3 (Validar): só existe na CRN depois que o Rodrigo subir para a main
    from crn.regras import at3_ligacoes_microsip as at3
except ImportError:
    at3 = None
from crn.regras._comum import deduplicar, criada_pela_ia

# --- negocios ARQUIVADOS: a busca em lote por ids (GET /v2/deals?ids=) nao devolve deals arquivados, entao ficavam sem
# titulo, sem dono e sem "Reuniao Validada?" (a reuniao entrava como se fosse validada). Paliativo no painel: o que faltar
# no lote e buscado um a um (GET /v2/deals/{id}, que devolve o arquivado com is_archived=true). O ideal e mover para a CRN.
from concurrent.futures import ThreadPoolExecutor as _TPE
_ARQUIVADOS = {}
_deals_por_ids_crn = pipedrive.deals_por_ids


def _deal_individual(did, params):
    if did in _ARQUIVADOS:
        return _ARQUIVADOS[did]
    try:
        p = {"include_option_labels": params.get("include_option_labels", "true")}
        d = (pipedrive._get(f"{pipedrive._base('v2')}/deals/{did}", p) or {}).get("data")
    except Exception as e:                      # 404 = apagado de vez; nao derruba o painel
        print("deal individual falhou:", did, repr(e), flush=True)
        return None
    if d:
        _ARQUIVADOS[did] = d
    return d


def _deals_por_ids_com_arquivados(ids, **params):
    out = list(_deals_por_ids_crn(ids, **params))
    achados = {d.get("id") for d in out}
    faltam = sorted({i for i in ids if i} - achados)[:400]
    if faltam:
        with _TPE(max_workers=6) as ex:
            for d in ex.map(lambda i: _deal_individual(i, params), faltam):
                if d:
                    out.append(d)
    return out


pipedrive.deals_por_ids = _deals_por_ids_com_arquivados


def _tit(deal, did):
    """Titulo do negocio; arquivado leva a marca (ARQUIVADO)."""
    t = (deal or {}).get("title") or ("Negocio " + str(did))
    return t + " (ARQUIVADO)" if (deal or {}).get("is_archived") else t


app = Flask(__name__, static_folder=None)

def env(nome, padrao=None):
    """Le variavel de ambiente limpando aspas/espacos (o painel da Vercel e o
    Import .env costumam trazer o valor entre aspas)."""
    v = os.environ.get(nome, padrao)
    if v is None:
        raise RuntimeError(f"Variavel de ambiente {nome} nao definida")
    return str(v).strip().strip('"').strip("'").strip()


PIPEDRIVE_DOMAIN = env("PIPEDRIVE_DOMAIN")
PIPEDRIVE_API_TOKEN = env("PIPEDRIVE_API_TOKEN")
CSV_URL = env("COLABORADORES_CSV_URL")
# opcionais -- se nao configuradas ainda, a secao "Distribuicao de Leads"
# simplesmente devolve um erro tratado nessa rota, sem derrubar o resto do app
DISTRIBUICAO_RESUMO_CSV_URL = env("DISTRIBUICAO_RESUMO_CSV_URL", "")
DISTRIBUICAO_LOG_CSV_URL = env("DISTRIBUICAO_LOG_CSV_URL", "")
# aba "escala_comercial" da planilha config_dashs (a CRN le a mesma variavel; a
# Distribuicao de Leads tem a propria leitura operacional)
ESCALA_COMERCIAL_CSV_URL = env("ESCALA_COMERCIAL_CSV_URL", "")
PIPEDRIVE_BASE_URL = "https://" + PIPEDRIVE_DOMAIN
REFRESH_SECONDS = int(env("REFRESH_SECONDS", 1200))  # 20 min

# ── nomes que a CRN espera (a Vercel continua com as variaveis de sempre) ──
os.environ.setdefault("PIPEDRIVE_TOKEN", PIPEDRIVE_API_TOKEN)
if ESCALA_COMERCIAL_CSV_URL:
    os.environ["ESCALA_COMERCIAL_CSV_URL"] = ESCALA_COMERCIAL_CSV_URL

# COLABORADORES_CSV_URL e a MESMA planilha de Colab e Metas (confirmado): as URLs das abas
# saem dela trocando o gid. Se URL_COLAB / URL_METAS ja estiverem nas variaveis, valem elas.
GID_COLAB = os.environ.get("GID_COLAB", "1782440078")   # fontes/planilhas.md
GID_METAS = os.environ.get("GID_METAS", "0")


def _url_aba(base, gid):
    p = urlsplit(base)
    q = dict(parse_qsl(p.query, keep_blank_values=True))
    q["gid"] = str(gid)
    q.setdefault("single", "true")
    q.setdefault("output", "csv")
    return urlunsplit((p.scheme, p.netloc, p.path, urlencode(q), p.fragment))


os.environ.setdefault("URL_COLAB", _url_aba(CSV_URL, GID_COLAB))
os.environ.setdefault("URL_METAS", _url_aba(CSV_URL, GID_METAS))


# ---- autenticacao (login obrigatorio, usuarios na aba de acessos da planilha) ----
# Aba com as colunas USUARIO, SENHA, PAPEL (admin, sniper ou olympus) e ATIVO (sim/nao).
#   URL_ACESSOS  = link CSV publicado da aba; OU
#   GID_ACESSOS  = gid da aba na mesma planilha do Colab (usa COLABORADORES_CSV_URL com esse gid).
# Sem nenhuma das duas, vale o formato antigo USUARIOS_PRIVILEGIADOS ("usuario:hash_sha256,...") como admin.
# AUTH_SECRET = string aleatoria longa para assinar o token
GID_ACESSOS = (os.environ.get("GID_ACESSOS", "") or "").strip().strip('"').strip("'")
URL_ACESSOS = env("URL_ACESSOS", "") or (_url_aba(CSV_URL, GID_ACESSOS) if GID_ACESSOS else "")
PAPEIS_VALIDOS = ("admin", "sniper", "olympus")
PAPEL_TIME = {"sniper": "SNIPER", "olympus": "OLYMPUS"}   # papel de time ve so o proprio time; admin ve tudo


def _carrega_usuarios_antigo():
    raw = os.environ.get("USUARIOS_PRIVILEGIADOS", "") or ""
    raw = raw.strip().strip('"').strip("'").strip()
    users = {}
    for par in raw.split(","):
        par = par.strip()
        if not par or ":" not in par:
            continue
        u, h = par.split(":", 1)
        users[u.strip().lower()] = h.strip().lower()
    return users

USUARIOS_PRIV = _carrega_usuarios_antigo()
AUTH_SECRET = (os.environ.get("AUTH_SECRET", "") or "troque-este-segredo").encode()
TOKEN_HORAS = 12  # validade do login
ACESSOS_TTL = 60  # a aba de acessos e relida a cada minuto: desativar alguem vale quase na hora
_acessos_cache = {"t": 0.0, "d": None}


def _acessos():
    """{usuario_norm: {"senha", "papel"}} so dos ATIVOS, lido da aba de acessos.
    None = aba nao configurada (vale o formato antigo). Erro de leitura sem cache levanta excecao."""
    if not URL_ACESSOS:
        return None
    agora = time.time()
    if _acessos_cache["d"] is not None and agora - _acessos_cache["t"] < ACESSOS_TTL:
        return _acessos_cache["d"]
    try:
        resp = requests.get(URL_ACESSOS, timeout=15)
        resp.raise_for_status()
        resp.encoding = "utf-8"
        out = {}
        for l in csv.DictReader(io.StringIO(resp.text)):
            h = {norm(k or ""): (v or "").strip() for k, v in l.items()}
            u = norm(h.get("usuario", ""))
            papel = norm(h.get("papel", ""))
            if not u or papel not in PAPEIS_VALIDOS or norm(h.get("ativo", "")) not in ("sim", "s", "true", "1", "x"):
                continue
            out[u] = {"senha": h.get("senha", ""), "papel": papel}
        _acessos_cache.update(t=agora, d=out)
        return out
    except Exception:
        if _acessos_cache["d"] is not None:      # planilha fora do ar: segue com a ultima leitura
            return _acessos_cache["d"]
        raise


def _sha256(txt):
    return hashlib.sha256(txt.encode("utf-8")).hexdigest()


def confere_login(usuario, senha):
    """Papel da pessoa se usuario/senha estiverem certos e ativos; senao None."""
    u = norm(usuario)
    senha = str(senha or "").strip()
    ac = _acessos()
    if ac is None:                                 # formato antigo: hash sha256, tudo admin
        h = USUARIOS_PRIV.get(u)
        return "admin" if h and hmac.compare_digest(h, _sha256(senha)) else None
    reg = ac.get(u)
    if reg and reg["senha"] and hmac.compare_digest(reg["senha"].encode(), senha.encode()):
        return reg["papel"]
    return None


def gera_token(usuario, papel):
    exp = int(time.time()) + TOKEN_HORAS * 3600
    corpo = f"{usuario}|{papel}|{exp}"
    assinatura = hmac.new(AUTH_SECRET, corpo.encode(), hashlib.sha256).hexdigest()
    return base64.urlsafe_b64encode(f"{corpo}|{assinatura}".encode()).decode()


def valida_token(token):
    """(usuario, papel) se o token for valido e nao expirado; senao None."""
    if not token:
        return None
    try:
        bruto = base64.urlsafe_b64decode(token.encode()).decode()
        usuario, papel, exp, assinatura = bruto.rsplit("|", 3)
        esperado = hmac.new(AUTH_SECRET, f"{usuario}|{papel}|{exp}".encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(esperado, assinatura):
            return None
        if int(exp) < int(time.time()):
            return None
        return usuario, papel
    except Exception:
        return None


def sessao(req):
    """{'usuario', 'papel'} do header Authorization: Bearer <token>, ou None. Confere a aba de acessos:
    quem foi desativado (ATIVO=nao) ou removido perde o acesso mesmo com token valido; papel vale o da aba."""
    auth = req.headers.get("Authorization", "")
    if not auth.startswith("Bearer "):
        return None
    t = valida_token(auth[7:])
    if not t:
        return None
    usuario, papel = t
    try:
        ac = _acessos()
    except Exception:
        ac = False                                  # nao consegui ler a aba: confio no token por ora
    if ac is None:
        if norm(usuario) not in USUARIOS_PRIV:
            return None
    elif ac is not False:
        reg = ac.get(norm(usuario))
        if not reg:
            return None
        papel = reg["papel"]
    return {"usuario": usuario, "papel": papel}


def eh_privilegiado(req):
    return sessao(req) is not None


def time_forcado(req):
    """Time a que a pessoa fica restrita (papel sniper/olympus); None = admin ou sem login."""
    s = sessao(req)
    return PAPEL_TIME.get(s["papel"]) if s else None


client = PipedriveClient(PIPEDRIVE_DOMAIN, PIPEDRIVE_API_TOKEN)


MESES_NOME = ["janeiro", "fevereiro", "março", "abril", "maio", "junho",
              "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]

TTL = 300
# dados: leituras do Pipedrive/planilhas por mes; "csv", "dist_*" e "escala" sao da Distribuicao de Leads
_cache = {"dados": {}, "csv": None, "meta": None, "acts": {}, "deals": {}, "current": {}}
_lock = threading.Lock()
_locks_chave = defaultdict(threading.Lock)


def sem_acento(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s)) if unicodedata.category(c) != "Mn")


def norm(s):
    return norm_crn(s)


def _cache_seguro(chave, ttl, buscar, tamanho=None):
    """Cache com 2 protecoes contra leitura incompleta do Pipedrive:
    1) se a busca falhar, devolve a ultima leitura boa (se houver);
    2) se vier com QUEDA GRANDE (>10%) em relacao a ultima leitura boa, refaz a busca uma vez.
    Uma busca por chave de cada vez (as abas pedem juntas, a segunda espera a primeira)."""
    with _locks_chave[chave]:
        with _lock:
            c = _cache["dados"].get(chave)
        if c and time.time() - c["ts"] < ttl:
            return c["v"]
        try:
            v = buscar()
            if c and tamanho and tamanho(c["v"]) >= 20 and tamanho(v) < 0.9 * tamanho(c["v"]):
                print(f"[dados] queda suspeita {tamanho(c['v'])} -> {tamanho(v)}; refazendo a busca")
                v = buscar()
        except Exception as e:
            if c:
                print("[dados] falha ao atualizar, usando a ultima leitura boa:", e)
                return c["v"]
            raise
        with _lock:
            _cache["dados"][chave] = {"ts": time.time(), "v": v}
        return v


def parse_ym(texto):
    try:
        y, m = map(int, str(texto).split("-"))
        if 1 <= m <= 12:
            return y, m
    except Exception:
        pass
    h = fuso.hoje_brasil()
    return h.year, h.month


# ---------- contexto do mes (Colab + Metas + usuarios do Pipedrive) ----------

def usuarios_pipedrive():
    return _cache_seguro(("usuarios",), 600, pipedrive.usuarios)


def funis_pipedrive():
    return _cache_seguro(("funis",), 600, pipedrive.funis)


# Squads exibidos no painel (pedido do painel, nao regra da CRN). So quem esta nesses squads na Colab do mes aparece.
COLUNAS_NOMEADAS_TIME = os.environ.get("AUDITORIA_COLUNAS_TIME", "SNIPER")
TIMES_EXIBIDOS = {t.strip().upper() for t in os.environ.get("TIMES_EXIBIDOS", "SNIPER,ELITE,OLYMPUS").split(",") if t.strip()}


def _licenciado(squad):
    return norm(squad).startswith("licenciad")      # P7: Licenciados fora por padrao


def contexto_mes(ano, mes):
    """Quem e SDR / closer / lideranca no mes, pela CRN: papel pela planilha de Metas (R2),
    squad pela Colab do mes (P8 colab_do_mes), lideranca que agenda pela M6."""
    def montar():
        colab = fontes.carregar_colab(ano, mes)
        metas = fontes.carregar_metas(ano, mes)
        users = usuarios_pipedrive()
        id_por_nome = {}
        for uid, nome in users.items():
            id_por_nome.setdefault(norm(nome), uid)
        colab_por_nome = {p["nome_norm"]: p for p in colab}

        def time_de(nome_norm, padrao="SEM TIME"):
            p = colab_por_nome.get(nome_norm)
            return p["squad"].upper() if p and p["squad"] else padrao

        def licenc(nome_norm):
            p = colab_por_nome.get(nome_norm)
            return bool(p) and _licenciado(p["squad"])

        sdrs, closers = {}, {}
        for m in metas:
            if licenc(m["nome_norm"]):
                continue
            if m["papel"] == "sdr":
                sdrs[m["nome"]] = time_de(m["nome_norm"])
            elif m["papel"] == "closer":
                closers[m["nome"]] = time_de(m["nome_norm"])

        # lideranca que agenda (head e team leader de squad so-SDR + extras da config)
        lq_ids = m6.lideranca_que_agenda(colab, id_por_nome)
        lideres = {}
        for uid in lq_ids:
            nome = users.get(uid, "")
            p = colab_por_nome.get(norm(nome))
            nivel = h1.nivel(p, colab) if p else "team_leader"
            lideres[nome] = "Head" if nivel in ("head", "gerente") else "Team Leader"
            sdrs[nome] = time_de(norm(nome), "SNIPER")
        # todos os lideres/heads (H1) -- a M6 precisa deles para a regra do dono do deal
        lid_ids = {id_por_nome[p["nome_norm"]] for p in colab
                   if h1.nivel(p, colab) in ("gerente", "head", "team_leader") and p["nome_norm"] in id_por_nome}
        sdr_ids = {id_por_nome[m["nome_norm"]] for m in metas if m["papel"] == "sdr" and m["nome_norm"] in id_por_nome}
        sdrs = {n: t for n, t in sdrs.items() if t in TIMES_EXIBIDOS}
        closers = {n: t for n, t in closers.items() if t in TIMES_EXIBIDOS}
        lideres = {n: c for n, c in lideres.items() if n in sdrs}
        return {
            "ano": ano, "mes": mes, "users": users, "id_por_nome": id_por_nome,
            "nomes_exibidos": {p["nome_norm"] for p in colab if p["squad"].upper() in TIMES_EXIBIDOS},
            "sdrs": sdrs, "closers": closers, "lideres": lideres,
            "sdr_ids": sdr_ids, "lideranca_ids": lid_ids, "lq_ids": set(lq_ids),
            "meta_reunioes": {m["nome_norm"]: m["meta_reunioes"] for m in metas},
        }
    return _cache_seguro(("ctx", ano, mes), 600, montar)


def meses_disponiveis():
    """Meses com linha na Colab (ate 18 para tras); o mes atual sempre entra."""
    hoje = fuso.hoje_brasil()
    pares = [(hoje.year, hoje.month)]
    try:
        linhas = fontes.ler_csv("URL_COLAB")
        a, m = hoje.year, hoje.month
        for _ in range(18):
            m -= 1
            if m == 0:
                a, m = a - 1, 12
            try:
                fontes.carregar_colab(a, m, linhas=linhas)
                pares.append((a, m))
            except fontes.FonteInvalida:
                continue
    except Exception as e:
        print("[meses] nao consegui ler a Colab:", e)
    return [{"value": f"{a}-{m:02d}", "label": f"{MESES_NOME[m-1]}/{a}"} for a, m in pares]


# ---------- dados do periodo (atividades + deals) ----------

def _id_atividade_ou_obj(a):
    return a.get("id") if a.get("id") is not None else id(a)


def dados_periodo(ano, mes):
    """Atividades de reuniao / no-show / reagendamento do mes (+1 dia de margem) e os deals delas.
    Reunioes feitas: m6.carregar_periodo (busca padrao da M6). As nao feitas e os no-shows/reagendamentos
    entram pela mesma busca por periodo, so GET."""
    ini = date(ano, mes, 1)
    fim = date(ano, mes, calendar.monthrange(ano, mes)[1])

    def buscar():
        base = m6.carregar_periodo(ini, fim)
        um = timedelta(days=1)
        reu, ns, rg = tipo_atividade("reuniao"), tipo_atividade("no_show"), tipo_atividade("reagendamento")
        extra = pipedrive.atividades_do_periodo(ini - um, fim + um, tipos=[reu], done=False)
        extra += pipedrive.atividades_do_periodo(ini - um, fim + um, tipos=[ns, rg])
        acts, vistos = [], set()
        for a in list(base["atividades"]) + extra:
            k = _id_atividade_ou_obj(a)
            if k in vistos:
                continue
            vistos.add(k)
            acts.append(a)
        deals = {d["id"]: d for d in base["deals"]}
        faltam = [a.get("deal_id") for a in acts if a.get("deal_id") and a.get("deal_id") not in deals]
        if faltam:
            for d in pipedrive.deals_por_ids(faltam):
                deals[d["id"]] = d
        lista = list(deals.values())
        validados, donos = m6.mapas_dos_deals(lista)
        return {"ini": ini, "fim": fim, "acts": acts, "deals": deals,
                "status_do_deal": m6.status_dos_deals(lista),
                "deals_validados": validados, "dono_do_deal": donos}
    return _cache_seguro(("periodo", ano, mes), TTL, buscar, tamanho=lambda v: len(v["acts"]))


def _junta_dados(ps):
    """Junta os dados de varios meses (atividades sem repeticao, deals e mapas de validacao)."""
    P = dict(ps[0])
    if len(ps) > 1:
        acts, vistos = [], set()
        for q in ps:
            for a in q["acts"]:
                k = _id_atividade_ou_obj(a)
                if k not in vistos:
                    vistos.add(k)
                    acts.append(a)
        P["acts"] = acts
        for chave in ("deals", "status_do_deal", "deals_validados", "dono_do_deal"):
            if chave not in ps[0]:
                continue
            if isinstance(ps[0][chave], dict):
                junto = {}
                for q in ps:
                    junto.update(q.get(chave) or {})
            else:
                junto = set()
                for q in ps:
                    junto |= set(q.get(chave) or ())
            P[chave] = junto
    return P


def _meses_entre(de, ate):
    y, m, out = de.year, de.month, []
    while (y, m) <= (ate.year, ate.month):
        out.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def dados_intervalo(de, ate):
    """Dados de reunioes entre `de` e `ate` (Brasilia), podendo atravessar meses: junta os meses inteiros
    ja em cache e recorta o periodo (ini/fim) para o intervalo pedido."""
    P = _junta_dados([dados_periodo(y, m) for y, m in _meses_entre(de, ate)])
    P["ini"], P["fim"] = de, ate
    return P


def dados_periodo_leve(ano, mes):
    """So o que a aba Taxas % precisa: as reunioes FEITAS do mes (busca padrao da M6) e os deals delas.
    Nao busca no-show, reagendamento nem reuniao nao feita (a M6 so valida reuniao feita), entao e bem mais rapida.
    Se o periodo completo do mes ja estiver em cache (outra aba abriu antes), usa ele."""
    with _lock:
        c = _cache["dados"].get(("periodo", ano, mes))
    if c and time.time() - c["ts"] < TTL:
        return c["v"]
    ini = date(ano, mes, 1)
    fim = date(ano, mes, calendar.monthrange(ano, mes)[1])

    def buscar():
        base = m6.carregar_periodo(ini, fim)
        acts = list(base["atividades"])
        deals = {d["id"]: d for d in base["deals"]}
        faltam = [a.get("deal_id") for a in acts if a.get("deal_id") and a.get("deal_id") not in deals]
        if faltam:
            for d in pipedrive.deals_por_ids(faltam):
                deals[d["id"]] = d
        validados, donos = m6.mapas_dos_deals(list(deals.values()))
        return {"ini": ini, "fim": fim, "acts": acts, "deals": deals,
                "deals_validados": validados, "dono_do_deal": donos}
    return _cache_seguro(("periodo_leve", ano, mes), TTL, buscar, tamanho=lambda v: len(v["acts"]))


def carimbo(ano=None, mes=None, extra=""):
    agora = fuso.agora_brasil()
    partes = [f"CRN {crn.versao()}",
              "Squads: " + " e ".join(sorted(TIMES_EXIBIDOS))]
    if extra:
        partes.append(extra)
    partes.append("Atualizado: " + agora.strftime("%d/%m/%Y %H:%M"))
    return " · ".join(partes)


# ---------- construcao do dashboard ----------

def novo_contador(com_validada=False):
    base = {"planned": 0, "done": 0, "no_show": 0, "reagendada": 0, "nao_validada": 0}
    if com_validada:
        base["validada"] = 0
    return base


def soma_contadores(dest, src):
    for k in dest:
        dest[k] += src.get(k, 0)


def _soma_em(counter, a, validada, nao_valida):
    tipo = a.get("type")
    counter["planned"] += 1
    if tipo == tipo_atividade("reuniao") and a.get("done") in (True, 1):
        counter["done"] += 1
        if validada and "validada" in counter:
            counter["validada"] += 1
        if nao_valida:
            counter["nao_validada"] += 1
    elif tipo == tipo_atividade("no_show"):
        counter["no_show"] += 1
    elif tipo == tipo_atividade("reagendamento"):
        counter["reagendada"] += 1


def _feita(a):
    return a.get("done") is True or a.get("done") == 1 or a.get("status") == "done"


def _hora(a):
    m = fuso.atividade_momento(a)
    return m.strftime("%H:%M") if m else ""


def _status_rotulo(a, validada, nao_valida, agora):
    s = st1.status(a, agora)            # ST1: Reagendada / No-show / Feita / Vencida / Planejada
    if s == "No-show":
        return "No Show"
    if s == "Feita":
        if validada:
            return "Validada"
        if nao_valida:
            return "Feita/Não validada"
    return s or "Planejada"


def ganhos_do_mes_por_origem(ano, mes, closer_ids):
    """Painel (nao e regra oficial): reconcilia as VENDAS do mes de cada closer (deals ganhos no mes, dono do deal, M1)
    pela reuniao que as originou. Devolve uid -> {"mes": [...], "outros": [...], "sem": [...]}:
      mes    = reuniao feita do proprio closer NESTE mes (e campo Reuniao Validada? diferente de "Nao")
      outros = reuniao feita do proprio closer so em OUTRO mes (idem)
      sem    = o resto, com o motivo: "Reuniao Validada? = Nao" / "Reuniao so em nome de outra pessoa" /
               "Sem reuniao feita no negocio" (reuniao criada pela IA nao conta, como na RC1)."""
    ids_set = set(closer_ids)

    def dono(d):
        return responsavel_id({"owner_id": d.get("owner_id"), "user_id": d.get("user_id")})

    def buscar():
        ini = date(ano, mes, 1)
        fim = date(ano, mes, calendar.monthrange(ano, mes)[1])
        ganhos = [d for d in pipedrive.ganhos_do_periodo(ini, fim) if dono(d) in ids_set]
        if not ganhos:
            return {}
        status = m6.status_dos_deals(ganhos)
        acts = pipedrive.atividades_dos_deals([d["id"] for d in ganhos], tipos=[tipo_atividade("reuniao")], done=True)
        out = {}
        for d in ganhos:
            uid = dono(d)
            feitas = [a for a in acts.get(d["id"], []) if feita_crn(a) and not criada_pela_ia(a)]
            minhas = [a for a in feitas if responsavel_id(a) == uid]
            dias = [m.date() for m in (fuso.atividade_momento(a) for a in minhas) if m]
            gd = fuso.data_brasil(d.get("won_time"))
            it = {"id": d["id"], "title": _tit(d, d["id"]),
                  "url": PIPEDRIVE_BASE_URL + "/deal/" + str(d["id"]),
                  "valor": d.get("value") or 0,
                  "ganho_em": gd.isoformat() if gd else "", "reuniao_em": max(dias).isoformat() if dias else "",
                  "validacao": status.get(d["id"]) or "", "motivo": ""}
            if status.get(d["id"]) == "nao":
                bucket, it["motivo"] = "sem", "Reunião Validada? = Não"
            elif not dias:
                bucket = "sem"
                it["motivo"] = "Reunião só em nome de outra pessoa" if feitas else "Sem reunião feita no negócio"
            elif any(x.year == ano and x.month == mes for x in dias):
                bucket = "mes"
            else:
                bucket = "outros"
            out.setdefault(uid, {"mes": [], "outros": [], "sem": []})[bucket].append(it)
        return out
    return _cache_seguro(("ganhos_origem", ano, mes), TTL, buscar,
                         tamanho=lambda v: sum(len(x) for u in v.values() for x in u.values()))


def _build_dashboard_generico(pessoas, ano, mes, privilegiado=False, com_validada=False, lideres=None):
    """pessoas = {nome: time}. Closer (com_validada=False) ou SDR (com_validada=True).
    Totais: RC1 (agendadas, feitas, nao validadas, no-show, reagendadas). Validadas: M6.
    Dia a dia, status e listas: as mesmas atividades que a RC1 contou (do_tipo)."""
    ctx = contexto_mes(ano, mes)
    P = dados_periodo(ano, mes)
    ini, fim = P["ini"], P["fim"]
    users, pipelines = ctx["users"], funis_pipedrive()
    ultimo = fim.day
    agora = fuso.agora_brasil()
    reu = tipo_atividade("reuniao")

    ids = {}
    nao_encontrados = []
    for nome in pessoas:
        uid = ctx["id_por_nome"].get(norm(nome))
        if uid is None:
            nao_encontrados.append(nome)
        else:
            ids[nome] = uid
    ids_set = set(ids.values())

    tot_rc1 = rc1.reunioes_closer(P["acts"], ini, fim, closer_ids=ids_set, status_do_deal=P["status_do_deal"])
    listas = por_responsavel(do_tipo(P["acts"], ["reuniao", "no_show", "reagendamento"], ini, fim,
                                     so_feitas=False, responsaveis=ids_set, sem_ia=True))
    validas_ids = set()
    if com_validada:
        val = m6.reunioes_validadas(P["acts"], ini, fim, deals_validados=P["deals_validados"],
                                    dono_do_deal=P["dono_do_deal"], sdr_ids=ctx["sdr_ids"],
                                    lideranca_ids=ctx["lideranca_ids"], lideranca_que_agenda_ids=ctx["lq_ids"])
        for lst in val.values():
            validas_ids |= {_id_atividade_ou_obj(a) for a in lst}
        val_por_resp = {r: len(l) for r, l in val.items()}
    else:
        val_por_resp = {}
    status_atual = {did: d.get("status") for did, d in P["deals"].items()}

    combined_days = {d: novo_contador(com_validada) for d in range(1, ultimo + 1)}
    geral_dia = {d: [] for d in range(1, ultimo + 1)}
    month_total = novo_contador(com_validada)
    por_closer = []
    por_time = defaultdict(lambda: novo_contador(com_validada))
    por_time_days = {}

    for nome, time_c in sorted(pessoas.items()):
        if time_c not in por_time_days:
            por_time_days[time_c] = {d: novo_contador(com_validada) for d in range(1, ultimo + 1)}
        uid = ids.get(nome)
        if uid is None:
            continue
        lista = listas.get(uid, [])
        c_days = {d: novo_contador(com_validada) for d in range(1, ultimo + 1)}
        c_pipes = defaultdict(lambda: novo_contador(com_validada))
        c_criadas = {"proprio": 0, "outro": 0}
        c_criadas_days = {d: {"proprio": 0, "outro": 0} for d in range(1, ultimo + 1)}
        c_met_days = {d: {"proprio_done": 0, "proprio_validada": 0, "ganhos_done": 0, "ganhos_validada": 0}
                      for d in range(1, ultimo + 1)}
        feitas_dia = {d: [] for d in range(1, ultimo + 1)}
        validas_dia = {d: [] for d in range(1, ultimo + 1)}
        c_negocios_mes, c_negocios_dia = {}, {d: [] for d in range(1, ultimo + 1)}
        proprio_done = proprio_val = 0

        for a in lista:
            dia = fuso.atividade_dia(a)
            if dia is None or dia.year != ano or dia.month != mes:
                continue
            d = dia.day
            did = a.get("deal_id")
            deal = P["deals"].get(did) or {}
            eh_reu = a.get("type") == reu
            feita = eh_reu and _feita(a)
            valida = com_validada and feita and _id_atividade_ou_obj(a) in validas_ids
            nao_valida = feita and P["status_do_deal"].get(did) == "nao"

            for alvo in (c_days[d], combined_days[d], por_time_days[time_c][d]):
                _soma_em(alvo, a, valida, nao_valida)
            pid = deal.get("pipeline_id")
            pnome = pipelines.get(pid, f"Funil {pid}") if pid else "Sem funil"
            _soma_em(c_pipes[pnome], a, valida, nao_valida)

            chave = "proprio" if pr1.marcada_pelo_proprio(a) else "outro"      # PR1
            c_criadas[chave] += 1
            c_criadas_days[d][chave] += 1
            if feita:
                feitas_dia[d].append(a)
                if chave == "proprio":
                    proprio_done += 1
                    c_met_days[d]["proprio_done"] += 1
                    if valida:
                        proprio_val += 1
                        c_met_days[d]["proprio_validada"] += 1
                # SDR: validada pela M6 (atribuicao). Closer: reuniao feita cujo deal nao esta como "Nao" (M6: so "Nao" exclui)
                if valida or (not com_validada and not nao_valida):
                    validas_dia[d].append(a)

            if privilegiado:
                titulo = _tit(deal, did)
                url = PIPEDRIVE_BASE_URL + "/deal/" + str(did)
                status = _status_rotulo(a, valida, nao_valida, agora)
                status_negocio = {"open": "Aberto", "won": "Ganho", "lost": "Perdido"}.get(
                    deal.get("status"), deal.get("status") or "—")
                chave_rec = (str(a.get("due_date")), str(a.get("due_time") or ""), a.get("id") or 0)
                atual = c_negocios_mes.get(did)
                if atual is None or chave_rec > atual["_rec"]:
                    c_negocios_mes[did] = {"id": did, "title": titulo, "url": url, "status": status,
                                           "status_negocio": status_negocio, "_rec": chave_rec}
                item = {"id": did, "title": titulo, "url": url, "hora": _hora(a), "tipo": a.get("type"),
                        "done": bool(feita), "status": status, "status_negocio": status_negocio,
                        "validacao": P["status_do_deal"].get(did) or ""}
                c_negocios_dia[d].append(item)
                geral_dia[d].append({**item, "closer": nome, "time": time_c})

        # ganhos (CV2): das feitas / validadas, quantos negocios estao ganhos hoje
        for d in range(1, ultimo + 1):
            c_met_days[d]["ganhos_done"] = cv2.conversao(feitas_dia[d], status_atual)["ganhas"]
            c_met_days[d]["ganhos_validada"] = cv2.conversao(validas_dia[d], status_atual)["ganhas"]
        todas_feitas = [a for d in feitas_dia.values() for a in d]
        todas_validas = [a for d in validas_dia.values() for a in d]

        r = tot_rc1.get(uid, {})
        c_total = novo_contador(com_validada)
        c_total.update({"planned": r.get("agendadas", 0), "done": r.get("feitas", 0),
                        "no_show": r.get("no_show", 0), "reagendada": r.get("reagendadas", 0),
                        "nao_validada": r.get("nao_validadas", 0)})
        if com_validada:
            c_total["validada"] = val_por_resp.get(uid, 0)
        soma_contadores(month_total, c_total)
        soma_contadores(por_time[time_c], c_total)

        por_closer.append({
            "name": nome, "time": time_c,
            "lideranca": (lideres or {}).get(nome),
            "meta_reunioes": ((ctx.get("meta_reunioes") if isinstance(ctx, dict) else None) or {}).get(norm(nome)),
            "total": c_total,
            "days": [{"dia": d, "counter": c_days[d]} for d in range(1, ultimo + 1)],
            "by_pipeline": dict(c_pipes),
            "criadas": c_criadas,
            "criadas_days": [{"dia": d, "c": c_criadas_days[d]} for d in range(1, ultimo + 1)],
            "met_days": [{"dia": d, "c": c_met_days[d]} for d in range(1, ultimo + 1)],
            "proprio_done": proprio_done,
            "proprio_validada": proprio_val,
            "ganhos_done": cv2.conversao(todas_feitas, status_atual)["ganhas"],
            "ganhos_validada": cv2.conversao(todas_validas, status_atual)["ganhas"],
            "conv_validada": cv2.conversao(todas_validas, status_atual),
            "negocios": sorted(({k: v for k, v in n.items() if k != "_rec"} for n in c_negocios_mes.values()),
                               key=lambda x: x["id"]) if privilegiado else [],
            "negocios_dia": ([{"dia": d, "itens": sorted(c_negocios_dia[d], key=lambda x: x["hora"])}
                              for d in range(1, ultimo + 1)] if privilegiado else []),
        })

    por_closer.sort(key=lambda x: (bool(x.get("lideranca")), -x["total"]["planned"], x["name"]))
    return {
        "generated_at": fuso.agora_brasil().isoformat(),
        "year": ano, "month": mes,
        "month_label": f"{MESES_NOME[mes-1]}/{ano}",
        "carimbo": carimbo(),
        "days": [{"dia": d, "counter": combined_days[d]} for d in range(1, ultimo + 1)],
        "month_total": month_total,
        "por_time": dict(por_time),
        "por_time_days": {t: [{"dia": d, "counter": dd[d]} for d in range(1, ultimo + 1)]
                          for t, dd in por_time_days.items()},
        "por_closer": por_closer,
        "geral_dia": ([{"dia": d, "itens": sorted(geral_dia[d], key=lambda x: (x["hora"], x["closer"]))}
                       for d in range(1, ultimo + 1)] if privilegiado else []),
        "nao_encontrados": nao_encontrados,
    }


def _filtra(pessoas, time_filtro, quem_filtro):
    if time_filtro and time_filtro.upper() != "TODOS":
        pessoas = {n: t for n, t in pessoas.items() if str(t).upper() == time_filtro.upper()}
    if quem_filtro and quem_filtro.upper() != "TODOS":
        pessoas = {n: t for n, t in pessoas.items() if n == quem_filtro}
    return pessoas


def build_dashboard(ano, mes, time_filtro=None, closer_filtro=None, privilegiado=False):
    ctx = contexto_mes(ano, mes)
    return _build_dashboard_generico(_filtra(ctx["closers"], time_filtro, closer_filtro), ano, mes,
                                     privilegiado, com_validada=False)


def build_dashboard_sdr(ano, mes, time_filtro=None, sdr_filtro=None, privilegiado=False):
    ctx = contexto_mes(ano, mes)
    return _build_dashboard_generico(_filtra(ctx["sdrs"], time_filtro, sdr_filtro), ano, mes,
                                     privilegiado, com_validada=True, lideres=ctx["lideres"])


# ---------- auditoria: para quais closers cada SDR marca ----------

def build_auditoria_sdr(ano, mes, time_filtro=None, date_de=None, date_ate=None):
    """Closer x quem agendou, na mesma visao da aba Closers: reunioes FEITAS do closer (RC1: atividade no nome do
    closer, com negocio, sem IA) agrupadas por QUEM CRIOU a atividade (PR1). Valida ou nao: o campo vai em cada
    negocio (validada) e o front filtra. Criador que nao e SDR/lideranca cai em "Outros"; o proprio closer, em
    "Proprio closer"."""
    if date_de and date_ate:                 # intervalo escolhido no filtro (pode atravessar meses)
        ano, mes = date_ate.year, date_ate.month
        ctx = contexto_mes(ano, mes)
        P = dados_intervalo(date_de, date_ate)
    else:
        ctx = contexto_mes(ano, mes)
        P = dados_periodo(ano, mes)
    users = ctx["users"]
    do_time = lambda n: (not time_filtro) or norm(ctx["sdrs"].get(n, "")) == norm(time_filtro)
    lideres = {n: c for n, c in ctx["lideres"].items() if do_time(n)}
    sdrs = {n: t for n, t in ctx["sdrs"].items() if n not in ctx["lideres"] and do_time(n)}

    closer_ids = {ctx["id_por_nome"][norm(n)] for n in ctx["closers"] if norm(n) in ctx["id_por_nome"]}
    base = do_tipo(P["acts"], ["reuniao"], P["ini"], P["fim"], so_feitas=True, responsaveis=closer_ids, sem_ia=True)

    # colunas por nome: so o time Sniper (ou o time do usuario, se a sessao for de um time); o resto vira "Outros SDRs"
    time_nome = norm(time_filtro or COLUNAS_NOMEADAS_TIME)
    nomeados = {n: t for n, t in {**sdrs, **lideres}.items() if norm(ctx["sdrs"].get(n, t)) == time_nome}
    sdrs = {n: t for n, t in sdrs.items() if n in nomeados}
    lideres = {n: c for n, c in lideres.items() if n in nomeados}
    uid_pessoa = {}
    for n in nomeados:
        u = ctx["id_por_nome"].get(norm(n))
        if u is not None:
            uid_pessoa[u] = n
    agrup = defaultdict(lambda: defaultdict(list))      # chave (nome | "__proprio" | "__outros") -> closer -> negocios
    for a in base:
        did = a.get("deal_id")
        closer = users.get(responsavel_id(a)) or f"user {responsavel_id(a)}"
        criador = _criador_id(a)
        if pr1.marcada_pelo_proprio(a):
            chave = "__proprio"
        elif criador in uid_pessoa:
            chave = uid_pessoa[criador]
        else:
            chave = "__outros"
        if time_filtro and chave in ("__proprio", "__outros"):
            continue
        t = _tit(P["deals"].get(did), did)
        if chave == "__outros":
            t += " · criada por " + str(users.get(criador) or criador or "(sem criador)")
        dia = fuso.atividade_dia(a)
        agrup[chave][closer].append({"id": did, "title": t, "url": PIPEDRIVE_BASE_URL + "/deal/" + str(did),
                                     "validada": P["status_do_deal"].get(did) != "nao",
                                     "st": P["status_do_deal"].get(did) or "",
                                     "data": str(dia) if dia else "", "hora": _hora(a)})

    def pessoa(nome, label, chave):
        por_closer = agrup.get(chave, {})
        lista = sorted(por_closer.items(), key=lambda x: (-len(x[1]), x[0]))
        return {"nome": nome, "label": label, "encontrado": True, "total": sum(len(v) for v in por_closer.values()),
                "closers": [{"closer": k, "qtd": len(v), "negocios": sorted(v, key=lambda x: x["id"])} for k, v in lista]}

    # Validacao por closer (mesma conta da aba Closers): reunioes feitas, campo "Reuniao Validada?" do negocio
    vcont = defaultdict(lambda: {"vol": 0, "sim": 0, "vazio": 0, "nao": 0})
    vitens = defaultdict(list)
    for a in base:
        c = users.get(responsavel_id(a)) or f"user {responsavel_id(a)}"
        did = a.get("deal_id")
        vcont[c]["vol"] += 1
        st = P["status_do_deal"].get(did)
        if st in ("sim", "vazio", "nao"):
            vcont[c][st] += 1
        dia = fuso.atividade_dia(a)
        vitens[c].append({"id": did, "title": _tit(P["deals"].get(did), did),
                          "url": PIPEDRIVE_BASE_URL + "/deal/" + str(did), "st": st or "",
                          "data": str(dia) if dia else "", "hora": _hora(a)})
    validacao = [{"closer": c, **v, "itens": sorted(vitens[c], key=lambda x: (x["data"], x["hora"], x["id"]))}
                 for c, v in sorted(vcont.items(), key=lambda x: (-x[1]["vol"], x[0]))]

    # Motivos de perda (P1): negocios PERDIDOS que tiveram reuniao feita no mes, 1 vez por negocio
    por_deal = {}
    for a in base:
        did = a.get("deal_id")
        d = P["deals"].get(did) or {}
        if d.get("status") != "lost":
            continue
        chave_rec = (str(a.get("due_date")), str(a.get("due_time") or ""), a.get("id") or 0)
        if did not in por_deal or chave_rec > por_deal[did][0]:
            por_deal[did] = (chave_rec, a, d)
    mot = defaultdict(list)
    for did, (_, a, d) in por_deal.items():
        crit = _criador_id(a)
        sdr_nome = "Próprio closer" if pr1.marcada_pelo_proprio(a) else (users.get(crit) or str(crit or "(sem criador)"))
        dia = fuso.atividade_dia(a)
        perdido = fuso.data_brasil(d.get("lost_time"))
        mot[p1.motivo(d)].append({
            "id": did, "title": _tit(d, did),
            "url": PIPEDRIVE_BASE_URL + "/deal/" + str(did),
            "closer": users.get(responsavel_id(a)) or f"user {responsavel_id(a)}", "sdr": sdr_nome,
            "data": str(dia) if dia else "", "hora": _hora(a), "st": P["status_do_deal"].get(did) or "",
            "perdido_em": perdido.isoformat() if perdido else ""})
    motivos = [{"motivo": m, "qtd": len(v), "itens": sorted(v, key=lambda x: (x["data"], x["hora"], x["id"]))}
               for m, v in sorted(mot.items(), key=lambda x: (-len(x[1]), x[0]))]

    # Conversao por closer (CV2 sobre as validadas do mes) e ganhos do mes vindos de reunioes de OUTROS meses
    rot_neg = {"won": "Ganho", "open": "Aberto", "lost": "Perdido"}
    nome_closer = {u: users.get(u) or f"user {u}" for u in closer_ids}
    por_closer_deal = defaultdict(dict)   # uid -> deal -> reuniao feita mais recente do mes (todas; o front filtra 'Nao' no modo so validadas)
    for a in base:
        did = a.get("deal_id")
        chave_rec = (str(a.get("due_date")), str(a.get("due_time") or ""), a.get("id") or 0)
        u = responsavel_id(a)
        atual = por_closer_deal[u].get(did)
        if atual is None or chave_rec > atual[0]:
            por_closer_deal[u][did] = (chave_rec, a)
    conversao = []
    for u in sorted(closer_ids, key=lambda x: nome_closer[x]):
        itens = []
        for did, (_, a) in por_closer_deal.get(u, {}).items():
            d = P["deals"].get(did) or {}
            dia = fuso.atividade_dia(a)
            itens.append({"id": did, "title": _tit(d, did),
                          "url": PIPEDRIVE_BASE_URL + "/deal/" + str(did), "hora": _hora(a),
                          "data": str(dia) if dia else "", "st": "val", "vl": P["status_do_deal"].get(did) or "",
                          "sn": rot_neg.get(d.get("status"), "")})
        tc = ctx["closers"].get(nome_closer[u]) if isinstance(ctx["closers"], dict) else ""
        conversao.append({"name": nome_closer[u], "time": tc or "", "itens": sorted(itens, key=lambda x: (x["data"], x["hora"], x["id"])),
                          "orig": {"outros": []}})

    outros = []
    if "__proprio" in agrup:
        outros.append(pessoa("Próprio closer", "", "__proprio"))
    if "__outros" in agrup:
        outros.append(pessoa("Outros SDRs", "", "__outros"))
    return {
        "year": ano, "month": mes,
        "month_label": ((date_de.strftime("%d/%m/%Y") if date_de == date_ate else f"{date_de.strftime('%d/%m/%Y')} a {date_ate.strftime('%d/%m/%Y')}")
                        if (date_de and date_ate) else f"{MESES_NOME[mes-1]}/{ano}"),
        "carimbo": carimbo(),
        "sdrs": [pessoa(n, t, n) for n, t in sorted(sdrs.items())],
        "liderancas": [pessoa(n, c, n) for n, c in sorted(lideres.items())],
        "outros": outros,
        "validacao": validacao,
        "motivos": motivos,
        "conversao": conversao,
    }


# ---------- evolucao por horario (LP1 + FR2 + L3) ----------

def _deals_atualizados_desde(desde):
    """Deals mexidos desde `desde` (inclui reaplicacoes: a LP1 usa a Data da ultima aplicacao).
    Busca unica por periodo, compartilhada por todos os SDRs."""
    ini_utc = datetime(desde.year, desde.month, desde.day, tzinfo=fuso.TZ_BR).astimezone(fuso.UTC)
    return pipedrive.deals(updated_since=ini_utc.strftime("%Y-%m-%dT%H:%M:%SZ"),
                           include_option_labels="true")


def _deals_do_periodo(desde):
    return _cache_seguro(("deals_lp1", desde.isoformat()), 900,
                         lambda: _deals_atualizados_desde(desde), tamanho=len)


def _atividades_criadas(desde, ate):
    """Reunioes criadas (add_time, Brasilia) entre desde e ate. A busca e pelo dia da reuniao: vai de
    uma semana antes (registro retroativo) ate 60 dias depois do fim."""
    ini = desde - timedelta(days=7)
    fim = ate + timedelta(days=60)
    return _cache_seguro(("reunioes_criadas", desde.isoformat(), ate.isoformat()), 900,
                         lambda: pipedrive.atividades_do_periodo(ini, fim, tipos=[tipo_atividade("reuniao")]),
                         tamanho=len)


def evolucao_horario_sdr(nome_sdr, desde_str, ate_str=None):
    """Para UMA SDR, entre `desde` e `ate` (Brasilia):
    - Leads por hora: LP1 (primeiro proprietario), hora da Data da ultima aplicacao
      (sem hora na data, hora do add_time do deal em Brasilia).
    - Agendados por hora: base da FR2 (reuniao criada pela SDR, sem as da IA), hora do add_time em Brasilia.
    - Prazo: L3 (dias entre a criacao e o dia da reuniao). Faixas mesmo dia / dia seguinte / mais adiante
      sao escolha do painel. Registro retroativo (negativo) fica fora das faixas e e contado a parte."""
    hoje = fuso.hoje_brasil()
    ctx = contexto_mes(hoje.year, hoje.month)
    sdr_id = ctx["id_por_nome"].get(norm(nome_sdr))
    if not sdr_id:
        return {"erro": "SDR nao encontrada no Pipedrive", "por_hora": [], "total": {}}
    try:
        desde = datetime.strptime(desde_str, "%Y-%m-%d").date()
    except Exception:
        desde = hoje - timedelta(days=7)
    try:
        ate = datetime.strptime(ate_str, "%Y-%m-%d").date() if ate_str else hoje
    except Exception:
        ate = hoje

    por_hora = {h: {"leads": 0, "agendados": 0} for h in range(24)}

    # ---- leads: LP1 ----
    sdr_nomes = {norm(n) for n in ctx["sdrs"]}
    opcoes_q = _cache_seguro(("opcoes_qualificador",), 3600, lambda: pipedrive.opcoes_campo(campo("qualificador")))
    for d in _deals_do_periodo(desde):
        if not lp1.entra(d):
            continue
        quem = lp1.primeiro_proprietario(d, sdr_nomes, ctx["users"], opcoes_q)
        if norm(quem) != norm(nome_sdr):
            continue
        ap, tem_hora = fuso.ultima_aplicacao(cf(d, campo("ultima_aplicacao")))
        criado = fuso.para_brasil(d.get("add_time"))
        if ap is None:
            marco_dia, hora = (criado.date() if criado else None), (criado.hour if criado else None)
        elif tem_hora:
            marco_dia, hora = ap.date(), ap.hour
        else:                                   # so data: dia da aplicacao, hora do add_time
            marco_dia, hora = ap, (criado.hour if criado else None)
        if marco_dia is None or hora is None or not (desde <= marco_dia <= ate):
            continue
        por_hora[hora]["leads"] += 1

    # ---- agendados: FR2 / prazo: L3 ----
    prazo = {"mesmo_dia": 0, "dia_seguinte": 0, "mais_adiante": 0, "sem_data": 0, "retroativos": 0}
    reu = tipo_atividade("reuniao")
    mine = [a for a in _atividades_criadas(desde, ate)
            if a.get("type") == reu and a.get("deal_id") and responsavel_id(a) == sdr_id and not criada_pela_ia(a)]
    for a in deduplicar(mine):
        criada = fuso.para_brasil(a.get("add_time"))
        if criada is None or not (desde <= criada.date() <= ate):
            continue
        por_hora[criada.hour]["agendados"] += 1
        dias, retro = l3.lead_time_agendamento(a)
        if retro:
            prazo["retroativos"] += 1
        elif dias is None:
            prazo["sem_data"] += 1
        elif dias == 0:
            prazo["mesmo_dia"] += 1
        elif dias == 1:
            prazo["dia_seguinte"] += 1
        else:
            prazo["mais_adiante"] += 1

    total_leads = sum(v["leads"] for v in por_hora.values())
    total_ag = sum(v["agendados"] for v in por_hora.values())
    base_prazo = total_ag - prazo["retroativos"]
    return {
        "sdr": nome_sdr, "desde": desde.isoformat(), "ate": ate.isoformat(),
        "por_hora": [{"hora": h, "leads": por_hora[h]["leads"], "agendados": por_hora[h]["agendados"]} for h in range(24)],
        "total": {"leads": total_leads, "agendados": total_ag},
        "taxa_agendamento": round(total_ag / total_leads * 100, 1) if total_leads else 0.0,
        "prazo_agendamento": prazo,
        "pct_agendado_dia_seguinte": round(prazo["dia_seguinte"] / base_prazo * 100, 1) if base_prazo > 0 else 0.0,
        "carimbo": carimbo(extra="Leads: LP1 por Data da última aplicação · Prazo: mesmo dia = 0 dia, dia seguinte = 1, mais adiante = 2+ (L3)"),
    }


# ---------- taxas: reunioes marcadas fora da escala (OP2) ----------

# Subareas da planilha de escala que este painel nao mostra (ex.: Vanguard). Ficam fora da leitura, entao uma linha
# repetida ou errada delas nao derruba a escala dos squads que o painel olha. Troque por variavel, se precisar.
ESCALA_SUBAREAS_IGNORADAS = {norm(x) for x in env("ESCALA_SUBAREAS_IGNORADAS", "vanguard").split(",") if x.strip()}


def _carrega_escala_do_painel():
    """Escala pela CRN (fontes.carregar_escala), so com as linhas das subareas que o painel olha."""
    linhas = fontes.ler_csv("ESCALA_COMERCIAL_CSV_URL")
    col = next((h for h in (linhas[0].keys() if linhas else []) if norm(h) == "subarea"), None)
    if col and ESCALA_SUBAREAS_IGNORADAS:
        linhas = [l for l in linhas if norm(l.get(col, "")) not in ESCALA_SUBAREAS_IGNORADAS]
    return fontes.carregar_escala(linhas)


def _escala():
    try:
        return _cache_seguro(("escala_crn",), 600, _carrega_escala_do_painel), None
    except Exception as e:
        return {}, str(e)


def _subarea_da_sdr(escala, nome, time_sdr, dia):
    """Subarea da escala a usar para a SDR naquele dia: a do time dela; se nao houver, a unica linha do dia."""
    nn, dsem = norm(nome), fontes.DIAS[dia.weekday()]
    subs = [sub for (n, sub, d) in escala if n == nn and d == dsem]
    if norm(time_sdr) in subs:
        return norm(time_sdr)
    return subs[0] if len(subs) == 1 else None


def _criador_id(a):
    """Quem criou a atividade (v2: creator_user_id; v1: created_by_user_id; pode vir como objeto)."""
    c = a.get("creator_user_id", a.get("created_by_user_id"))
    return c.get("id", c.get("value")) if isinstance(c, dict) else c


def reunioes_fora_da_escala(ano, mes, date_de=None, date_ate=None, liberados=None, time_filtro=None):
    """Por SDR: base = reunioes VALIDADAS pela M6 no periodo (o mesmo numero da aba Reunioes - SDRs).
    Cada uma e classificada: criada por outra pessoa (OP2 avalia quem criou, nao entra na conta do SDR),
    sem escala para o funil/dia, ou AVALIADA (dentro ou fora do turno, OP2)."""
    liberados = set(liberados or [])      # dias (data de criacao, Brasilia) tratados como trabalhados normais: nunca contam como fora
    ctx = contexto_mes(ano, mes)
    escala, erro_escala = _escala()
    pipelines = funis_pipedrive()
    di, df = (date_de, date_ate) if (date_de and date_ate) else (date(ano, mes, 1), date(ano, mes, calendar.monthrange(ano, mes)[1]))
    # PERIODO = dia em que o agendamento foi CRIADO (Brasilia). A reuniao pode ser em outro mes: busca do mes do periodo
    # ate o mes seguinte (agendada para frente), em paralelo, e depois recorta pela data de criacao.
    ini_busca = di.replace(day=1)
    prox = (df.replace(day=28) + timedelta(days=4)).replace(day=1)            # 1o dia do mes seguinte ao de `df`
    fim_busca = (prox.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)   # ultimo dia desse mes
    meses_busca = _meses_entre(ini_busca, fim_busca)
    with ThreadPoolExecutor(max_workers=len(meses_busca)) as ex:
        P = _junta_dados(list(ex.map(lambda ym: dados_periodo_leve(*ym), meses_busca)))
    val_all = m6.reunioes_validadas(P["acts"], ini_busca, fim_busca, deals_validados=P["deals_validados"],
                                    dono_do_deal=P["dono_do_deal"], sdr_ids=ctx["sdr_ids"],
                                    lideranca_ids=ctx["lideranca_ids"], lideranca_que_agenda_ids=ctx["lq_ids"])

    def _criada_no_periodo(a):
        c = fuso.para_brasil(a.get("add_time"))
        return bool(c) and di <= c.date() <= df
    val = {u: [a for a in lista if _criada_no_periodo(a)] for u, lista in val_all.items()}
    users = ctx["users"]
    lideres = ctx["lideres"]
    hoje = fuso.hoje_brasil()
    resultado = []
    funis_sem_escala = defaultdict(int)

    def item(a, deal, extra=""):
        criada = fuso.para_brasil(a.get("add_time"))
        return {"deal_id": a.get("deal_id"),
                "titulo": _tit(deal, a.get("deal_id")),
                "data_hora_criacao": criada.strftime("%d/%m/%Y %H:%M") if criada else "",
                "data_reuniao": (lambda m: m.strftime("%d/%m/%Y %H:%M") if hasattr(m, "hour") else (m.strftime("%d/%m/%Y") if m else ""))(fuso.atividade_momento(a)),
                "extra": extra, "url": PIPEDRIVE_BASE_URL + "/deal/" + str(a.get("deal_id"))}

    for nome, time_sdr in sorted(ctx["sdrs"].items()):
        if time_filtro and norm(time_sdr) != norm(time_filtro):
            continue
        uid = ctx["id_por_nome"].get(norm(nome))
        if uid is None:
            resultado.append({"nome": nome, "time": time_sdr, "entrada": None, "saida": None,
                              "lideranca": lideres.get(nome), "total_mes": 0, "avaliadas": 0, "fora_da_escala": 0,
                              "pct_fora_escala": 0.0, "exemplos": [], "motivos": {}, "detalhe": {},
                              "erro": "SDR nao encontrada no Pipedrive"})
            continue
        validadas = val.get(uid, [])
        motivos = {"criada_por_outro": 0, "sem_escala": 0, "dia_liberado": 0}
        detalhe = {"criada_por_outro": [], "sem_escala": [], "dia_liberado": []}
        avaliadas = fora = liberadas = 0
        exemplos = []

        def guarda(chave, it):
            motivos[chave] += 1
            if len(detalhe[chave]) < 500:
                detalhe[chave].append(it)
        for a in validadas:
            deal = P["deals"].get(a.get("deal_id")) or {}
            criador = _criador_id(a)
            if criador != uid:
                guarda("criada_por_outro", item(a, deal, "criada por " + str(users.get(criador) or criador)))
                continue
            funil = pipelines.get(deal.get("pipeline_id"), "")
            criada = fuso.para_brasil(a.get("add_time"))
            dia_criacao = criada.date() if criada else None
            if dia_criacao in liberados:
                liberadas += 1                       # dia liberado pelo usuario: dia todo desconsiderado, sem olhar escala
                guarda("dia_liberado", item(a, deal, "dia liberado"))
                continue
            r = None
            if not erro_escala and criada:
                # TESTE (nao e a OP2 oficial): escala da propria SDR = nome + dia da semana + subarea do TIME dela,
                # sem olhar o funil em que o negocio esta hoje. Sem a linha do time, vale a unica linha do dia.
                sub = _subarea_da_sdr(escala, nome, time_sdr, dia_criacao)
                r = op2.fora_da_escala(a, escala, nome, sub) if sub is not None else None
            if criada and dia_criacao.weekday() >= 5 and not erro_escala:
                r = True                             # sabado/domingo nao tem escala: criada no fim de semana = fora, mesmo com linha na planilha (so 'dias liberados' escapam)
                fds = True
            else:
                fds = False
            if r is None:
                funis_sem_escala[funil or "(funil vazio)"] += 1
                guarda("sem_escala", item(a, deal, "sem linha de escala no dia (funil " + (funil or "vazio") + ")"))
                continue
            avaliadas += 1
            if r:
                fora += 1
                if len(exemplos) < 500:
                    exemplos.append(item(a, deal, "fim de semana" if fds else ""))
        entrada = saida = None
        semana = []
        for (nn, sub_, dia_sem), (e, s_) in escala.items():
            if nn != norm(nome):
                continue
            semana.append((fontes.DIAS.index(dia_sem), f"{dia_sem} · {sub_}: {e.strftime('%H:%M')}–{s_.strftime('%H:%M')}"))
            if dia_sem == fontes.DIAS[hoje.weekday()] and entrada is None:
                entrada, saida = e.strftime("%H:%M:%S"), s_.strftime("%H:%M:%S")
        semana = [t for _, t in sorted(semana)]
        resultado.append({"nome": nome, "time": time_sdr, "lideranca": lideres.get(nome),
                          "entrada": entrada, "saida": saida, "total_mes": len(validadas), "avaliadas": avaliadas,
                          "fora_da_escala": fora, "dias_liberados": liberadas, "escala_semana": semana, "motivos": motivos, "detalhe": detalhe,
                          "pct_fora_escala": round(fora / avaliadas * 100, 1) if avaliadas else 0.0, "exemplos": exemplos})
    tv = sum(r["total_mes"] for r in resultado)
    ta = sum(r["avaliadas"] for r in resultado)
    fg = sum(r["fora_da_escala"] for r in resultado)
    if date_de and date_ate:
        periodo_label = f"{date_de.strftime('%d/%m/%Y')} a {date_ate.strftime('%d/%m/%Y')}"
    else:
        periodo_label = f"{MESES_NOME[mes-1]}/{ano}"
    return {
        "ano": ano, "mes": mes, "month_label": periodo_label,
        "escala_configurada": erro_escala is None and bool(escala), "erro_escala": erro_escala,
        "sdrs": resultado,
        "diagnostico": {"funis_sem_escala": dict(funis_sem_escala), "subareas_da_escala": sorted({sub for (_n, sub, _d) in escala})},
        "total": {"total_mes": tv, "avaliadas": ta, "fora_da_escala": fg, "pct_fora_escala": round(fg / ta * 100, 1) if ta else 0.0},
        "carimbo": carimbo(extra="Fora da escala (TESTE, não é a OP2 oficial): base = feitas e validadas do período (M6), sem olhar a última aplicação; escala pelo time da SDR + dia da semana, sem olhar o funil; fim de semana sem escala = fora; dias liberados = desconsiderados"),
    }


# ---------- ligacoes do dia (AT1) ----------

LIGACOES_TTL = 120   # ligacoes do dia mudam toda hora; cache curto


def _exige_at3():
    if at3 is None:
        raise RuntimeError("A regra AT3 (Ligação/MicroSIP) ainda não está na main da CRN. Peça ao Rodrigo para subir.")


def ligacoes_do_dia(time_filtro="SNIPER", tipo="todas"):
    """{nome: ligacoes feitas HOJE} dos SDRs do time. Hoje = dia de Brasilia.
    tipo: 'todas' (AT1), 'microsip' (AT3) ou 'normal' (AT1 sem MicroSIP)."""
    if tipo not in ("todas", "microsip", "normal"):
        tipo = "todas"
    if tipo != "todas":
        _exige_at3()
    hoje = fuso.hoje_brasil()
    ctx = contexto_mes(hoje.year, hoje.month)
    nomes = [n for n, t in ctx["sdrs"].items() if str(t).upper() == time_filtro.upper()]

    def buscar():
        return pipedrive.atividades_do_periodo(hoje, hoje, tipos=[tipo_atividade("ligacao")], done=True)
    acts = _cache_seguro(("ligacoes_acts", hoje.isoformat()), LIGACOES_TTL, buscar)
    fn = {"todas": at1.ligacoes_feitas, "microsip": getattr(at3, "ligacoes_microsip", None),
          "normal": getattr(at3, "ligacoes_normais", None)}[tipo]
    por_resp = fn(acts, hoje, hoje)
    por_pessoa = {}
    for nome in nomes:
        uid = ctx["id_por_nome"].get(norm(nome))
        if uid is not None:
            por_pessoa[nome] = len(por_resp.get(uid, []))
    rot = {"todas": "AT1", "microsip": "AT3 (Ligação/MicroSIP)", "normal": "AT1 sem MicroSIP"}[tipo]
    return {"date": hoje.isoformat(), "team": time_filtro, "tipo": tipo, "por_pessoa": por_pessoa,
            "total": sum(por_pessoa.values()), "carimbo": carimbo(extra=f"Ligações: {rot} (due_date em Brasília)")}


def ligacoes_sdr_mes(ano, mes, time_filtro=None, sdr_filtro=None):
    """Por SDR e por dia do mes: ligacoes normais (AT1 sem MicroSIP) e Ligacao/MicroSIP (AT3)."""
    _exige_at3()
    ctx = contexto_mes(ano, mes)
    ini = date(ano, mes, 1)
    fim = date(ano, mes, calendar.monthrange(ano, mes)[1])

    def buscar():
        return pipedrive.atividades_do_periodo(ini, fim, tipos=[tipo_atividade("ligacao")], done=True)
    acts = _cache_seguro(("ligacoes_mes", ano, mes), LIGACOES_TTL * 2, buscar)
    normais = at3.ligacoes_normais(acts, ini, fim)
    micro = at3.ligacoes_microsip(acts, ini, fim)
    pessoas = {}
    for nome, t in _filtra(ctx["sdrs"], time_filtro, sdr_filtro).items():
        uid = ctx["id_por_nome"].get(norm(nome))
        if uid is None:
            continue
        dias = {}
        for chave, base in (("n", normais), ("m", micro)):
            for a in base.get(uid, []):
                dia = fuso.atividade_dia(a).day
                dias.setdefault(dia, {"n": 0, "m": 0})[chave] += 1
        pessoas[nome] = {"time": str(t), "days": dias}
    return {"year": ano, "month": mes, "pessoas": pessoas,
            "carimbo": carimbo(extra="Ligações: AT1 separada em normais e AT3 (Ligação/MicroSIP)")}


def _parse_data_flex(texto):
    """Data em 'DD/MM/AAAA' ou 'AAAA-MM-DD' (com ou sem hora depois). None se vazia/invalida."""
    t = (texto or "").strip()
    if not t:
        return None
    t = t.replace(",", " ").split(" ")[0]
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            return datetime.strptime(t, fmt).date()
        except ValueError:
            continue
    return None


def carrega_distribuicao_resumo():
    """Le a aba de resumo de distribuicao de leads (planilha config_dashs):
    por colaborador, quantos leads ele deveria receber (QTD_REUNIOES),
    quantos ja recebeu hoje (RECEBIDAS_HOJE) e quantas reunioes atuais
    ele tem hoje (REUNIOES_ATUAIS_HOJE)."""
    if not DISTRIBUICAO_RESUMO_CSV_URL:
        raise RuntimeError("DISTRIBUICAO_RESUMO_CSV_URL nao configurada")
    with _lock:
        c = _cache.get("dist_resumo")
        if c and time.time() - c["ts"] < TTL:
            return c["rows"]
    resp = requests.get(DISTRIBUICAO_RESUMO_CSV_URL, timeout=30, allow_redirects=True,
                        headers={"User-Agent": "Mozilla/5.0"})
    resp.raise_for_status()
    resp.encoding = "utf-8"
    reader = csv.DictReader(io.StringIO(resp.text))

    def _int(v):
        v = (v or "").strip()
        return int(v) if v.lstrip("-").isdigit() else 0

    rows = []
    for r in reader:
        cargo = (r.get("CARGO") or "").strip()
        qtd = _int(r.get("QTD_REUNIOES"))
        atuais = _int(r.get("REUNIOES_ATUAIS_HOJE"))
        # VEZES_NA_FILA: peso na fila; vazio (ou invalido/0) vale 1
        vezes = _int(r.get("VEZES_NA_FILA")) or 1
        # status na fila (regras da planilha): so reconhece quem tem "Closer" no cargo;
        # meta 0 = so recebe credito de negocios reatribuidos, nunca entra na fila;
        # a fila e o teto da meta usam REUNIOES_ATUAIS_HOJE (nao RECEBIDAS_HOJE)
        if "closer" not in norm(cargo):
            status_fila = "cargo_invalido"
        elif qtd <= 0:
            status_fila = "sem_meta"
        elif atuais >= qtd:
            status_fila = "na_meta"
        else:
            status_fila = "na_fila"
        rows.append({
            "nome": (r.get("NOME") or "").strip(),
            "email": (r.get("EMAIL") or "").strip(),
            "cargo": cargo,
            "qtd_reunioes": qtd,
            "recebidas_hoje": _int(r.get("RECEBIDAS_HOJE")),
            "reunioes_atuais_hoje": atuais,
            "vezes_na_fila": vezes,
            "ajuste_fila": _int(r.get("AJUSTE_FILA")),
            "status_fila": status_fila,
            "falta_para_meta": max(0, qtd - atuais) if qtd > 0 else 0,
        })
    with _lock:
        _cache["dist_resumo"] = {"ts": time.time(), "rows": rows}
    return rows


def carrega_distribuicao_log():
    """Le a aba de log detalhado de distribuicao de leads (planilha
    config_dashs): cada linha e um lead distribuido a alguem, com
    DATA_HORA exata -- inclui trocas de proprietario (ALTERADO='Sim',
    NOVO_PROPRIETARIO preenchido). Este e o registro historico de
    "quando o lead mudou de dono" que o Pipedrive nao guarda sozinho."""
    if not DISTRIBUICAO_LOG_CSV_URL:
        raise RuntimeError("DISTRIBUICAO_LOG_CSV_URL nao configurada")
    with _lock:
        c = _cache.get("dist_log")
        if c and time.time() - c["ts"] < TTL:
            return c["rows"]
    resp = requests.get(DISTRIBUICAO_LOG_CSV_URL, timeout=30, allow_redirects=True,
                        headers={"User-Agent": "Mozilla/5.0"})
    resp.raise_for_status()
    resp.encoding = "utf-8"
    reader = csv.DictReader(io.StringIO(resp.text))

    rows = []
    for r in reader:
        data_hora_str = (r.get("DATA_HORA") or "").strip()
        dt = None
        try:
            dt = datetime.strptime(data_hora_str, "%d/%m/%Y, %H:%M:%S")
        except ValueError:
            pass
        reunioes_dia = (r.get("REUNIOES_DO_DIA") or "").strip()
        outro_dia_raw = (r.get("AGENDADA_OUTRO_DIA") or "").strip()
        dur_raw = (r.get("REUNIAO_DURACAO_MIN") or "").strip()
        rows.append({
            # REUNIAO_DATA / HORA / DURACAO_MIN (padrao 60) -- servem p/ checar escala e choque de horario
            "reuniao_data": _parse_data_flex(r.get("REUNIAO_DATA")),
            "reuniao_hora": _parse_hora_hhmmss(r.get("REUNIAO_HORA")),
            "duracao_min": int(float(dur_raw)) if dur_raw.replace(".", "", 1).isdigit() and float(dur_raw) > 0 else 60,
            "creditada_em": (r.get("CREDITADA_EM") or "").strip(),
            # AGENDADA_OUTRO_DIA agora traz a DATA da reuniao quando nao e hoje (antes era "Sim")
            "outro_dia_valor": outro_dia_raw,
            "data_hora": data_hora_str,
            "dt": dt,  # objeto datetime p/ ordenar -- nao serializavel, remover antes de devolver via API
            "deal_id": (r.get("DEAL_ID") or "").strip(),
            "colaborador": (r.get("COLABORADOR") or "").strip(),
            "funil": (r.get("FUNIL") or "").strip(),
            "reunioes_do_dia": int(reunioes_dia) if reunioes_dia.isdigit() else None,
            "alterado": (r.get("ALTERADO") or "").strip().lower() == "sim",
            "novo_proprietario": (r.get("NOVO_PROPRIETARIO") or "").strip() or None,
            "agendada_outro_dia": norm(outro_dia_raw) not in ("", "nao", "n", "0", "false"),
        })
    with _lock:
        _cache["dist_log"] = {"ts": time.time(), "rows": rows}
    return rows


def carrega_escala_comercial():
    """Le a aba "escala_comercial" da planilha config_dashs: Entrada/Saida
    de turno de cada pessoa comercial. Usada na aba "Taxas %" pra saber se
    uma reuniao foi marcada DEPOIS do fim do turno de quem marcou.
    Nomes de coluna tolerantes a grafia/acento (ex.: "Saida" ou "Saída")."""
    if not ESCALA_COMERCIAL_CSV_URL:
        raise RuntimeError("ESCALA_COMERCIAL_CSV_URL nao configurada")
    with _lock:
        c = _cache.get("escala")
        if c and time.time() - c["ts"] < TTL:
            return c["rows"]
    resp = requests.get(ESCALA_COMERCIAL_CSV_URL, timeout=30, allow_redirects=True,
                        headers={"User-Agent": "Mozilla/5.0"})
    resp.raise_for_status()
    resp.encoding = "utf-8"
    reader = csv.DictReader(io.StringIO(resp.text))

    def achar(*nomes):
        for col in nomes:
            alvo = norm(col)
            for h in reader.fieldnames or []:
                if norm(h) == alvo:
                    return h
        return None

    col_nome = achar("Nome", "NOME")
    col_entrada = achar("Entrada", "ENTRADA")
    col_saida = achar("Saida", "Saída", "SAIDA", "SAÍDA")
    col_cargo = achar("Cargo", "CARGO")
    col_time = achar("Subarea", "Time", "Equipe", "SUBAREA", "TIME")
    col_dias = achar("dias_semana", "Dias da semana", "Dias")
    faltando = [n for n, c in [("Nome", col_nome), ("Saida", col_saida)] if not c]
    if faltando:
        print("[escala_comercial] Colunas nao encontradas:", faltando, "| Cabecalhos:", reader.fieldnames)

    rows = []
    for r in reader:
        nome = (r.get(col_nome) or "").strip() if col_nome else ""
        if not nome:
            continue
        rows.append({
            "nome": nome,
            "entrada": (r.get(col_entrada) or "").strip() if col_entrada else "",
            "saida": (r.get(col_saida) or "").strip() if col_saida else "",
            "cargo": norm(r.get(col_cargo)) if col_cargo else "",
            "time": (r.get(col_time) or "").strip().upper() if col_time else "",
            "dias": _parse_dias_semana(r.get(col_dias)) if col_dias else None,
        })
    with _lock:
        _cache["escala"] = {"ts": time.time(), "rows": rows}
    return rows


_DIAS_NOMES = {"seg": 0, "ter": 1, "qua": 2, "qui": 3, "sex": 4, "sab": 5, "dom": 6}


def _parse_dias_semana(texto):
    """Dias da semana em que o turno vale -> set de 0..6 (0 = segunda). Aceita nomes
    ("seg,ter,qua", "Segunda a Sexta", "seg-sex") e numeros ISO 1..7 (1 = segunda, 7 = domingo;
    0 tambem vale domingo). Vazio ou ilegivel = None (turno vale todos os dias)."""
    import re as _re
    t = norm(texto)
    if not t:
        return None
    intervalo = bool(_re.search(r"\ba\b|-|ate", t))
    seq = []
    for w in _re.findall(r"[a-z]+|\d", t):
        if w in ("a", "ate", "e"):
            continue
        if w.isdigit():
            n = int(w)
            seq.append(6 if n in (0, 7) else (n - 1 if 1 <= n <= 6 else None))
        else:
            seq.append(_DIAS_NOMES.get(w[:3]))
    if not seq or None in seq:
        return None
    if intervalo and len(seq) == 2:
        out, i = set(), seq[0]
        while True:
            out.add(i)
            if i == seq[1]:
                break
            i = (i + 1) % 7
        return out
    return set(seq)


def escala_turno_por_nome():
    """{nome_normalizado: {"entrada": time|None, "saida": time|None, "dias": set|None}}"""
    out = {}
    for r in carrega_escala_comercial():
        out[norm(r["nome"])] = {"entrada": _parse_hora_hhmmss(r["entrada"]),
                                "saida": _parse_hora_hhmmss(r["saida"]), "dias": r.get("dias")}
    return out


def escala_saida_por_nome():
    """{nome_normalizado: 'HH:MM:SS'} -- horario de fim de turno de cada
    pessoa, tirado da escala comercial."""
    out = {}
    for r in carrega_escala_comercial():
        if r["saida"]:
            out[norm(r["nome"])] = r["saida"]
    return out


def escala_entrada_por_nome():
    """{nome_normalizado: 'HH:MM:SS'} -- horario de INICIO de turno de cada
    pessoa, tirado da escala comercial. Usada junto com escala_saida_por_nome
    na aba "Taxas %": uma reuniao marcada ANTES da entrada e tao "fora da
    escala" quanto uma marcada DEPOIS da saida (confirmado com o usuario a
    partir dos casos #112559 e #410476, ambos criados de manha, antes do
    turno da SDR comecar, e que so contavam como fora quando criados DEPOIS
    do fim do turno)."""
    out = {}
    for r in carrega_escala_comercial():
        if r["entrada"]:
            out[norm(r["nome"])] = r["entrada"]
    return out


def _parse_hora_hhmmss(texto):
    """Converte 'HH:MM' ou 'HH:MM:SS' num datetime.time. None se invalido/vazio."""
    texto = (texto or "").strip()
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(texto[:8], fmt).time()
        except ValueError:
            continue
    return None


# ---------- rotas ----------

def _erro(e):
    import traceback
    traceback.print_exc()
    if isinstance(e, fontes.FonteInvalida):
        return jsonify({"error": f"Planilha: {e}"}), 500
    return jsonify({"error": str(e)}), 500


@app.route("/crn-versao")
def crn_versao():
    """Regra 11 da CRN: publico, so a versao das regras em uso (nenhum dado)."""
    return jsonify({"versao": crn.versao()})


@app.route("/api/init")
def api_init():
    forcado = time_forcado(request)
    hoje = fuso.hoje_brasil()
    teams, aviso = [], None
    try:
        ctx = contexto_mes(hoje.year, hoje.month)
        teams = sorted({t for t in list(ctx["sdrs"].values()) + list(ctx["closers"].values())})
    except Exception as e:
        aviso = str(e)
        print("[init] contexto do mes indisponivel:", e)
    out = {
        "months": meses_disponiveis(),
        "current": f"{hoje.year}-{hoje.month:02d}",
        "teams": [forcado] if forcado else ["Todos"] + teams,
        "refresh_seconds": REFRESH_SECONDS,
        "crn": crn.versao(),
    }
    if aviso:
        out["aviso"] = aviso
    return jsonify(out)


@app.route("/api/closers")
def api_closers():
    ano, mes = parse_ym(request.args.get("month", ""))
    try:
        ctx = contexto_mes(ano, mes)
        return jsonify({"closers": ["Todos"] + sorted(_filtra(ctx["closers"], time_forcado(request), None))})
    except Exception as e:
        return _erro(e)


@app.route("/api/dashboard")
def api_dashboard():
    ano, mes = parse_ym(request.args.get("month", ""))
    try:
        return jsonify(build_dashboard(ano, mes, time_forcado(request) or request.args.get("team"), request.args.get("closer"),
                                       privilegiado=eh_privilegiado(request)))
    except Exception as e:
        return _erro(e)


@app.route("/api/sdrs")
def api_sdrs():
    ano, mes = parse_ym(request.args.get("month", ""))
    try:
        ctx = contexto_mes(ano, mes)
        return jsonify({"sdrs": ["Todos"] + sorted(_filtra(ctx["sdrs"], time_forcado(request), None))})
    except Exception as e:
        return _erro(e)


@app.route("/api/dashboard_sdr")
def api_dashboard_sdr():
    ano, mes = parse_ym(request.args.get("month", ""))
    try:
        return jsonify(build_dashboard_sdr(ano, mes, time_forcado(request) or request.args.get("team"), request.args.get("sdr"),
                                           privilegiado=eh_privilegiado(request)))
    except Exception as e:
        return _erro(e)


@app.route("/api/ligacoes_hoje")
def api_ligacoes_hoje():
    team = time_forcado(request) or request.args.get("team") or "SNIPER"
    try:
        return jsonify(ligacoes_do_dia(team, request.args.get("tipo") or "todas"))
    except Exception as e:
        return _erro(e)


@app.route("/api/ligacoes_sdr")
def api_ligacoes_sdr():
    ano, mes = parse_ym(request.args.get("month", ""))
    try:
        return jsonify(ligacoes_sdr_mes(ano, mes, time_forcado(request) or request.args.get("team") or None, request.args.get("sdr") or None))
    except Exception as e:
        return _erro(e)


@app.route("/api/auditoria_sdr")
def api_auditoria_sdr():
    # auditoria revela pra quem cada SDR marca -> so privilegiado
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito", "sdrs": []}), 401
    ano, mes = parse_ym(request.args.get("month", ""))
    de = ate = None
    try:
        de = datetime.strptime(request.args.get("de", ""), "%Y-%m-%d").date()
        ate = datetime.strptime(request.args.get("ate", ""), "%Y-%m-%d").date()
        if de > ate:
            de = ate = None
    except Exception:
        de = ate = None
    try:
        return jsonify(build_auditoria_sdr(ano, mes, time_forcado(request), de, ate))
    except Exception as e:
        return _erro(e)


@app.route("/api/evolucao_sdr")
def api_evolucao_sdr():
    # mostra quantos leads entraram por hora -> dado sensivel, so privilegiado
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    nome_sdr = request.args.get("sdr", "").strip()
    if not nome_sdr:
        return jsonify({"error": "informe ?sdr=<nome>"}), 400
    desde = request.args.get("desde", "").strip()
    if not desde:
        hoje = fuso.hoje_brasil()                       # default: segunda-feira desta semana
        desde = (hoje - timedelta(days=hoje.weekday())).isoformat()
    ate = request.args.get("ate", "").strip() or None   # opcional -- sem isso, vai ate hoje
    try:
        return jsonify(evolucao_horario_sdr(nome_sdr, desde, ate))
    except Exception as e:
        return _erro(e)


def _rastro_deal(ano, mes, date_de, date_ate, deal_id):
    """Diagnostico: o que a M6 e a tabela de fora da escala fazem com as atividades de UM negocio."""
    ctx = contexto_mes(ano, mes)
    P = dados_periodo(ano, mes)
    di, df = (date_de, date_ate) if (date_de and date_ate) else (P["ini"], P["fim"])
    val = m6.reunioes_validadas(P["acts"], di, df, deals_validados=P["deals_validados"],
                                dono_do_deal=P["dono_do_deal"], sdr_ids=ctx["sdr_ids"],
                                lideranca_ids=ctx["lideranca_ids"], lideranca_que_agenda_ids=ctx["lq_ids"])
    nomes = {v: k for k, v in ctx["id_por_nome"].items()}
    nas_validadas = {}
    for uid, lst in val.items():
        for a in lst:
            if str(a.get("deal_id")) == str(deal_id):
                nas_validadas.setdefault(nomes.get(uid, uid), []).append(a.get("id"))
    atividades = []
    for a in P["acts"]:
        if str(a.get("deal_id")) != str(deal_id):
            continue
        c = fuso.para_brasil(a.get("add_time"))
        atividades.append({"id": a.get("id"), "tipo": a.get("type"), "done": a.get("done"),
                           "owner": a.get("owner_id", a.get("user_id")), "criador": _criador_id(a),
                           "criada_br": c.strftime("%d/%m/%Y %H:%M (%a)") if c else None,
                           "due": f"{a.get('due_date')} {a.get('due_time')}"})
    return {"deal": deal_id, "periodo": f"{di} a {df}", "atividades_no_periodo": atividades,
            "negocio_validado": str(deal_id) in {str(x) for x in (P["deals_validados"] or [])},
            "dono_do_deal": (P["dono_do_deal"] or {}).get(int(deal_id)) if str(deal_id).isdigit() else None,
            "contada_na_m6_para": nas_validadas}


@app.route("/api/taxas_escala")
def api_taxas_escala():
    # reunioes fora do horario de escala -- dado operacional interno, so privilegiado
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    ano, mes = parse_ym(request.args.get("month", ""))
    date_de = date_ate = None
    de_str = request.args.get("de", "").strip()
    ate_str = request.args.get("ate", "").strip()
    if de_str and ate_str:
        try:
            date_de = datetime.strptime(de_str, "%Y-%m-%d").date()
            date_ate = datetime.strptime(ate_str, "%Y-%m-%d").date()
        except Exception:
            date_de = date_ate = None
    try:
        if request.args.get("deal"):
            if time_forcado(request):
                return jsonify({"error": "acesso restrito ao admin"}), 403
            return jsonify(_rastro_deal(ano, mes, date_de, date_ate, request.args.get("deal").strip()))
        lib = set()
        for x in (request.args.get("liberados", "") or "").split(","):
            try:
                lib.add(datetime.strptime(x.strip(), "%Y-%m-%d").date())
            except Exception:
                pass
        return jsonify(reunioes_fora_da_escala(ano, mes, date_de, date_ate, lib, time_forcado(request)))
    except Exception as e:
        return _erro(e)


@app.route("/api/debug_deals_owner")
def api_debug_deals_owner():
    """Diagnostico: mostra os negocios crus (add_time/update_time/status)
    de um owner, pra conferir o formato real das datas do Pipedrive.
    So privilegiado."""
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    oid = request.args.get("owner_id")
    if not oid:
        return jsonify({"error": "informe ?owner_id=<id>"}), 400
    try:
        deals = client.get_deals_by_owner(int(oid))
        resumo = [{"id": d.get("id"), "title": d.get("title"),
                   "add_time": d.get("add_time"), "update_time": d.get("update_time"),
                   "status": d.get("status")} for d in deals[:20]]
        return jsonify({"total": len(deals), "amostra": resumo})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


def analisa_log_distribuicao(rows):
    """Checagens das regras da fila sobre o log (so a ULTIMA linha de cada negocio vale: as
    anteriores sao tentativas; linha ALTERADO=Sim perdeu o credito e fica fora das checagens).
    Devolve {id(linha): {"fora_escala": bool|None, "choque": bool}}.
      - fora_escala: horario da REUNIAO (nao o da distribuicao) fora do turno do closer na escala
        comercial (Entrada e Saida inclusive, e so nos dias_semana do turno). None = sem escala/horario.
      - choque: o closer tem outra reuniao que se sobrepoe (inicio < fim do outro e vice-versa;
        duracao padrao 60 min). Reunioes colando (fim = inicio) nao conflitam."""
    ultima = {}
    for r in rows:
        did = r.get("deal_id")
        if not did or not r.get("dt"):
            continue
        a = ultima.get(did)
        if a is None or r["dt"] > a["dt"]:
            ultima[did] = r
    try:
        turnos = escala_turno_por_nome()
    except Exception:
        turnos = {}
    por_closer_dia = defaultdict(list)
    for r in ultima.values():
        if r.get("alterado") or not (r.get("reuniao_data") and r.get("reuniao_hora")):
            continue
        ini = datetime.combine(r["reuniao_data"], r["reuniao_hora"])
        por_closer_dia[(norm(r["colaborador"]), r["reuniao_data"])].append(
            (ini, ini + timedelta(minutes=r.get("duracao_min") or 60), r))
    out = {}
    for (nome, dia), lst in por_closer_dia.items():
        t = turnos.get(nome)
        for ini, fim, r in lst:
            choque = any(o is not r and ini < ofim and oini < fim for oini, ofim, o in lst)
            fora = None
            if t and t.get("entrada") and t.get("saida"):
                h = ini.time()
                dentro = t["entrada"] <= h <= t["saida"]
                if t.get("dias") is not None and dia.weekday() not in t["dias"]:
                    dentro = False
                fora = not dentro
            out[id(r)] = {"fora_escala": fora, "choque": choque}
    return out


def status_reuniao_mais_recente_do_deal(deal_id):
    """Desfecho mais ATUAL da reuniao de um negocio (Distribuicao de Leads): a atividade
    meeting/no_show/reagendamento mais recente do negocio (qualquer responsavel), com o status da ST1.
    Cache curto por deal_id."""
    with _lock:
        c = _cache["acts"].get(("status_deal", deal_id))
        if c and time.time() - c["ts"] < TTL:
            return c["status"]
    try:
        acts = client.get_activities_by_deal(deal_id)
    except Exception:
        acts = []
    recente, recente_chave = None, None
    for a in acts:
        mom = fuso.atividade_momento(a)
        dia = fuso.atividade_dia(a)
        if dia is None:
            continue
        chave = (mom.replace(tzinfo=None) if mom else datetime(dia.year, dia.month, dia.day))
        if recente_chave is None or chave > recente_chave:
            recente_chave, recente = chave, a
    if recente is None:
        status = "—"
    else:
        s = st1.status(recente)
        status = "No Show" if s == "No-show" else (s or "—")
    with _lock:
        _cache["acts"][("status_deal", deal_id)] = {"ts": time.time(), "status": status}
    return status


@app.route("/api/distribuicao_resumo")
def api_distribuicao_resumo():
    """Resumo por colaborador de quantos leads deveria receber, ja
    recebeu hoje, reunioes atuais hoje, e quantos negocios voltaram pra
    ele HOJE (redistribuicao -- ALTERADO=Sim no log, mesmo escopo do
    resto do resumo). So privilegiado -- dado operacional interno."""
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    try:
        rows = carrega_distribuicao_resumo()
        _hj = fuso.hoje_brasil()
        _nomes = contexto_mes(_hj.year, _hj.month)["nomes_exibidos"]
        rows = [r for r in rows if norm(r["nome"]) in _nomes]       # so os squads exibidos

        # quantos negocios voltaram pra cada colaborador HOJE -- cruza
        # com o log de distribuicao (ALTERADO=Sim, DATA_HORA de hoje).
        # compara por nome NORMALIZADO (sem acento/maiusculas) -- as duas
        # abas da planilha (resumo e log) podem grafar o mesmo nome de
        # forma diferente (ex.: "Caique Klein" vs "Caíque Klein"), o que
        # fazia a contagem falhar silenciosamente pra quem tinha acento.
        #
        # o MESMO deal pode aparecer varias vezes seguidas no log (tentativas
        # de distribuicao ate fechar com alguem, confirmado com o usuario) --
        # entao so a ULTIMA linha (maior DATA_HORA) de cada deal_id no dia
        # representa o resultado final; as anteriores sao so tentativas e
        # NAO devem contar.
        hoje = fuso.hoje_brasil()
        # ALTERADO=Sim (DATA_HORA de hoje): o negocio SAIU do COLABORADOR da
        # linha e foi para NOVO_PROPRIETARIO. Conta por colaborador de origem
        # e guarda pra quem foi. Cada (deal, colaborador, destino) conta uma vez.
        alt_por_pessoa = {}
        try:
            vistos = set()
            for r in carrega_distribuicao_log():
                if not (r["dt"] and r["dt"].date() == hoje and r["alterado"]):
                    continue
                chave = norm(r["colaborador"])
                k = (r["deal_id"], chave, norm(r["novo_proprietario"]))
                if not chave or k in vistos:
                    continue
                vistos.add(k)
                alt_por_pessoa.setdefault(chave, []).append(r["novo_proprietario"] or "—")
        except Exception:
            pass  # log ainda nao configurado -- so fica sem essa coluna preenchida

        for r in rows:
            dest = alt_por_pessoa.get(norm(r["nome"]), [])
            r["alterados_hoje"] = len(dest)
            cont = {}
            for d in dest:
                cont[d] = cont.get(d, 0) + 1
            r["alterados_para"] = [{"nome": n, "qtd": q} for n, q in cont.items()]

        rows = sorted(rows, key=lambda r: r["qtd_reunioes"], reverse=True)

        total = {
            "na_fila": sum(1 for r in rows if r["status_fila"] == "na_fila"),
            "qtd_reunioes": sum(r["qtd_reunioes"] for r in rows),
            "recebidas_hoje": sum(r["recebidas_hoje"] for r in rows),
            "reunioes_atuais_hoje": sum(r["reunioes_atuais_hoje"] for r in rows),
            "alterados_hoje": sum(r["alterados_hoje"] for r in rows),
        }

        return jsonify({"resumo": rows, "total": total})
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/distribuicao_log")
def api_distribuicao_log():
    """Log detalhado de distribuicao de leads (cada linha = um lead
    distribuido a alguem, com timestamp exato; ALTERADO=true quando o
    lead foi repassado depois pra outra pessoa). Filtrado pelo mes de
    referencia (?month=YYYY-MM; sem isso, usa o mes atual), mais
    recentes primeiro. So privilegiado -- dado operacional interno."""
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    mes = request.args.get("month", "")
    try:
        year, month = map(int, mes.split("-"))
    except Exception:
        hoje = fuso.hoje_brasil()
        year, month = hoje.year, hoje.month
    try:
        rows = carrega_distribuicao_log()
        todos = rows   # mesmos objetos: as checagens (escala/choque) olham o log inteiro
        _nomes = contexto_mes(year, month)["nomes_exibidos"]
        rows = [r for r in rows if r["dt"] and r["dt"].year == year and r["dt"].month == month
                and norm(r["colaborador"]) in _nomes]                # so os squads exibidos
        rows = sorted(rows, key=lambda r: r["dt"], reverse=True)
        limit = int(request.args.get("limit", "5000") or "5000")
        rows = rows[:limit]

        # status da reuniao (Feita/No Show/Reagendada/...) -- cruza com o
        # Pipedrive, dedupe por deal_id pra nao bater a API 2x pro mesmo negocio
        status_por_deal = {}
        for r in rows:
            did = r["deal_id"]
            if did and did not in status_por_deal:
                try:
                    status_por_deal[did] = status_reuniao_mais_recente_do_deal(int(did))
                except (ValueError, TypeError):
                    status_por_deal[did] = "—"

        try:
            flags = analisa_log_distribuicao(todos)
        except Exception:
            flags = {}
        out = [{
            "data_hora": r["data_hora"], "deal_id": r["deal_id"],
            "reuniao_data": r["reuniao_data"].strftime("%d/%m/%Y") if r.get("reuniao_data") else None,
            "reuniao_hora": r["reuniao_hora"].strftime("%H:%M") if r.get("reuniao_hora") else None,
            "duracao_min": r.get("duracao_min"),
            "creditada_em": r.get("creditada_em") or None,
            "outro_dia_valor": r.get("outro_dia_valor") or None,
            "fora_escala": (flags.get(id(r)) or {}).get("fora_escala"),
            "choque": (flags.get(id(r)) or {}).get("choque", False),
            "url": (PIPEDRIVE_BASE_URL + "/deal/" + r["deal_id"]) if r["deal_id"] else None,
            "colaborador": r["colaborador"], "funil": r["funil"],
            "reunioes_do_dia": r["reunioes_do_dia"],
            "alterado": r["alterado"], "novo_proprietario": r["novo_proprietario"],
            "agendada_outro_dia": r["agendada_outro_dia"],
            "status_reuniao": status_por_deal.get(r["deal_id"], "—"),
        } for r in rows]
        return jsonify({"log": out, "total": len(rows), "year": year, "month": month})
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/debug_m6")
def api_debug_m6():
    """Diagnostico (so privilegiado): para um negocio, mostra o que a M6 recebeu e o que ela decidiu.
    ?deal=<id>&month=YYYY-MM. Nao reimplementa regra: so expoe as entradas e a saida da CRN."""
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    did = request.args.get("deal", "").strip()
    if not did.isdigit():
        return jsonify({"error": "informe ?deal=<deal_id>"}), 400
    did = int(did)
    ano, mes = parse_ym(request.args.get("month", ""))
    try:
        ctx = contexto_mes(ano, mes)
        P = dados_periodo(ano, mes)
        nome = lambda uid: ctx["users"].get(uid, str(uid))
        deal = P["deals"].get(did)
        acts = [a for a in P["acts"] if a.get("deal_id") == did]
        val = m6.reunioes_validadas(P["acts"], P["ini"], P["fim"], deals_validados=P["deals_validados"],
                                    dono_do_deal=P["dono_do_deal"], sdr_ids=ctx["sdr_ids"],
                                    lideranca_ids=ctx["lideranca_ids"], lideranca_que_agenda_ids=ctx["lq_ids"])
        validadas = {a.get("id"): nome(r) for r, lst in val.items() for a in lst if a.get("deal_id") == did}
        dono = P["dono_do_deal"].get(did)
        return jsonify({
            "crn": crn.versao(),
            "deal": {"id": did, "no_periodo": deal is not None, "status": (deal or {}).get("status"),
                     "owner_id": dono, "owner": nome(dono),
                     "owner_eh_sdr": dono in ctx["sdr_ids"], "owner_eh_lideranca": dono in ctx["lideranca_ids"],
                     "status_validacao": P["status_do_deal"].get(did),
                     "validado": did in P["deals_validados"]},
            "atividades": [{
                "id": a.get("id"), "tipo": a.get("type"), "feita": _feita(a),
                "responsavel_id": responsavel_id(a), "responsavel": nome(responsavel_id(a)),
                "responsavel_eh_sdr": responsavel_id(a) in ctx["sdr_ids"],
                "responsavel_eh_lideranca_que_agenda": responsavel_id(a) in ctx["lq_ids"],
                "criador": nome(_criador_id(a)), "criada_pela_ia": criada_pela_ia(a),
                "dia": str(fuso.atividade_dia(a)), "hora": _hora(a),
                "m6_validada_para": validadas.get(a.get("id")),
            } for a in sorted(acts, key=lambda x: (str(x.get("due_date")), str(x.get("due_time"))))],
        })
    except Exception as e:
        return _erro(e)


@app.route("/api/debug_activity")
def api_debug_activity():
    """Diagnostico: mostra o JSON cru de UMA activity, pra ver o formato
    exato do campo customizado 'Reuniao Validada?'. So privilegiado."""
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    aid = request.args.get("id")
    if not aid:
        return jsonify({"error": "informe ?id=<activity_id>"}), 400
    try:
        raw = client.get_activity_raw(aid)
        return jsonify(raw)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/debug_deal")
def api_debug_deal():
    """Diagnostico: mostra o JSON cru de UM negocio, caso o campo
    'Reuniao Validada?' esteja no deal em vez da activity. So privilegiado."""
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    did = request.args.get("id")
    if not did:
        return jsonify({"error": "informe ?id=<deal_id>"}), 400
    try:
        raw = client.get_deal_raw(did)
        return jsonify(raw)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/debug_deal_compare")
def api_debug_deal_compare():
    """Diagnostico: busca o MESMO negocio de duas formas -- fetch individual
    (/deals/{id}) e fetch em lote (/deals?ids=...), que e como o dashboard
    de verdade busca. O Pipedrive as vezes omite custom_fields na busca em
    lote; isso mostra se e esse o problema. So privilegiado."""
    if not eh_privilegiado(request):
        return jsonify({"error": "acesso restrito"}), 401
    did = request.args.get("id")
    if not did:
        return jsonify({"error": "informe ?id=<deal_id>"}), 400
    try:
        individual = client.get_deal_raw(did)
        lote_map = client.get_deals_info([did])
        em_lote = lote_map.get(int(did)) if did.isdigit() else None
        if em_lote is None:
            em_lote = lote_map.get(did)
        return jsonify({
            "busca_individual (GET /deals/{id})": individual,
            "busca_em_lote (GET /deals?ids=..., como o dashboard usa)": em_lote,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/login", methods=["POST"])
def api_login():
    dados = request.get_json(silent=True) or {}
    usuario = str(dados.get("usuario", "")).strip()
    senha = str(dados.get("senha", ""))
    try:
        papel = confere_login(usuario, senha)
    except Exception as e:
        print("[login] nao consegui ler a aba de acessos:", e)
        return jsonify({"error": "nao consegui ler a planilha de acessos, tente de novo em instantes"}), 503
    if papel:
        return jsonify({"token": gera_token(norm(usuario), papel), "usuario": norm(usuario), "papel": papel})
    return jsonify({"error": "usuario ou senha invalidos"}), 401


@app.route("/api/me")
def api_me():
    s = sessao(request)
    return jsonify({"privilegiado": bool(s), "usuario": s and s["usuario"], "papel": s and s["papel"]})


# Login obrigatorio em toda a API. Ficam abertos so: a tela (HTML), login, me, versao da CRN, a lista de
# meses (/api/init, sem dado de negocio) e a LEITURA do SNIPER que o wallpaper da TV usa (placar e ligacoes).
_ABERTAS = {"/", "/api/index", "/api/login", "/api/me", "/crn-versao", "/api/init"}
_SO_ADMIN = ("/api/debug", "/api/distribuicao", "/api/evolucao_sdr")


@app.before_request
def exige_login():
    p = request.path
    if request.method == "OPTIONS" or p in _ABERTAS or not p.startswith("/api/"):
        return None
    if (request.method == "GET" and p in ("/api/dashboard_sdr", "/api/ligacoes_hoje")
            and (request.args.get("team") or "").strip().upper() == "SNIPER" and not request.args.get("sdr")):
        return None                                   # wallpaper do SNIPER
    s = sessao(request)
    if not s:
        return jsonify({"error": "login obrigatorio"}), 401
    if s["papel"] != "admin" and p.startswith(_SO_ADMIN):
        return jsonify({"error": "acesso restrito ao admin"}), 403
    return None


# CORS so de LEITURA nos dois endpoints publicos de reunioes -- permite que o
# wallpaper SNIPER (arquivo separado, fora do projeto) leia o placar do dia
@app.after_request
def cors_leitura(resp):
    if request.method == "GET" and request.path in ("/api/dashboard_sdr", "/api/dashboard", "/api/ligacoes_hoje", "/api/ligacoes_sdr", "/crn-versao"):
        resp.headers["Access-Control-Allow-Origin"] = "*"
    return resp


# servir o front (HTML vem embutido em front.py -- garante que vai no bundle)
# "/" = local; "/api/index" = destino do rewrite da Vercel (vercel.json)
@app.route("/")
@app.route("/api/index")
def index():
    return Response(HTML, mimetype="text/html")


# rotas de API "de verdade" que existem
_API_ROTAS = ("/crn-versao", "/api/init", "/api/closers", "/api/dashboard", "/api/sdrs", "/api/dashboard_sdr", "/api/login", "/api/me", "/api/auditoria_sdr", "/api/evolucao_sdr", "/api/debug_activity", "/api/debug_m6", "/api/debug_deal", "/api/debug_deal_compare", "/api/debug_deals_owner", "/api/distribuicao_resumo", "/api/distribuicao_log", "/api/taxas_escala", "/api/ligacoes_hoje", "/api/ligacoes_sdr")


@app.errorhandler(404)
def not_found(e):
    # so devolve erro JSON quando bate numa rota de API conhecida com metodo/params errados;
    # qualquer outro path desconhecido cai no front (SPA-like)
    if request.path in _API_ROTAS:
        return jsonify({"error": "rota nao encontrada", "path": request.path}), 404
    return Response(HTML, mimetype="text/html")


# entrypoint explicito para o runtime Python da Vercel (@vercel/python)
# procura por um objeto WSGI chamado "app", "application" ou "handler"
application = app
handler = app

if __name__ == "__main__":
    app.run(debug=True, port=5000, use_reloader=False)
