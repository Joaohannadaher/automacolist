# Lê duas abas do Excel e sincroniza com uma lista do SharePoint.
# Autenticação via Selenium — login manual na primeira vez, cookies salvos depois.

import os
import re
import sys
import logging
import json
import pickle
import unicodedata
from pathlib import Path
from datetime import datetime
from urllib.parse import urlparse, quote

import requests
import pandas as pd
from selenium import webdriver
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.support.ui import WebDriverWait

CONFIG_PATH = Path(__file__).parent / "config.json"
COOKIES_PATH = Path(__file__).parent / ".cookies.pkl"


def load_config():
    if not CONFIG_PATH.exists():
        logging.error("Arquivo config.json nao encontrado em %s", CONFIG_PATH)
        sys.exit(1)
    with open(CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)


LOG_DIR = Path(__file__).parent / "logs"
LOG_DIR.mkdir(exist_ok=True)


def setup_logging():
    log_file = LOG_DIR / f"sync_{datetime.now().strftime('%Y%m%d')}.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_file, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )


def normalize_nota(value) -> str | None:
    # Mantém zeros à esquerda e retorna None se vazio
    if pd.isna(value) or value is None:
        return None
    s = str(value).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = re.sub(r"\s+", "", s)
    return s if s else None


def normalize_text(value) -> str:
    if pd.isna(value) or value is None:
        return ""
    return str(value).strip()


def normalize_column_name(value) -> str:
    text = normalize_text(value).upper()
    text = "".join(
        char for char in unicodedata.normalize("NFKD", text)
        if not unicodedata.combining(char)
    )
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_dataframe_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [normalize_column_name(col) for col in df.columns]
    return df


def read_excel(excel_path: str, sheet_name_1: str, sheet_name_2: str) -> list[dict]:
    logging.info("Abrindo arquivo Excel: %s", excel_path)

    if not os.path.isfile(excel_path):
        raise FileNotFoundError(f"Arquivo Excel nao encontrado: {excel_path}")

    records: dict[str, dict] = {}

    # --- Planilha 1 (header na linha 1) ---
    try:
        df_proj = pd.read_excel(excel_path, sheet_name=sheet_name_1, dtype=str, header=1)
        df_proj = normalize_dataframe_columns(df_proj)
        logging.info("Planilha 1 (%s): %d linhas lidas", sheet_name_1, len(df_proj))
    except Exception as e:
        logging.error("Erro ao ler planilha 1 (%s): %s", sheet_name_1, e)
        raise

    count_proj = 0
    for _, row in df_proj.iterrows():
        raw_projeto = normalize_nota(row.get("PROJETO"))
        if raw_projeto is None:
            continue
        nota = raw_projeto
        status_sgo = normalize_text(row.get("STATUS_SGO"))
        status_material = normalize_text(row.get("STATUS_MATERIAL_ALM"))
        demanda = normalize_text(row.get("DEMANDA"))
        responsabilidade = normalize_text(row.get("RESPONSABILIDADE"))
        acao = normalize_text(row.get("ACAO"))
        projetista = normalize_text(row.get("PROJETISTA"))
        records[nota] = {
            "nota": nota,
            "status_sgo": status_sgo,
            "status_material": status_material,
            "demanda": demanda,
            "area_responsavel": responsabilidade,
            "acao": acao,
            "projetista": projetista,
            "tipo_controle": sheet_name_1,
        }
        count_proj += 1
    logging.info("Planilha 1: %d registros validos", count_proj)

    # --- Planilha 2 (header na linha 1) ---
    try:
        df_iop = pd.read_excel(excel_path, sheet_name=sheet_name_2, dtype=str, header=1)
        df_iop = normalize_dataframe_columns(df_iop)
        logging.info("Planilha 2 (%s): %d linhas lidas", sheet_name_2, len(df_iop))
    except Exception as e:
        logging.error("Erro ao ler planilha 2 (%s): %s", sheet_name_2, e)
        raise

    count_iop = 0
    for _, row in df_iop.iterrows():
        nota = normalize_nota(row.get("NOTA"))
        if nota is None:
            continue
        status_sgo = normalize_text(row.get("STATUS_SGO"))
        status_material = normalize_text(row.get("STATUS MATERIAIS ALMOXARIFADO"))
        demanda = normalize_text(row.get("DEMANDA"))
        responsabilidade = normalize_text(row.get("RESPONSABILIDADE"))
        acao = normalize_text(row.get("ACAO"))
        projetista = normalize_text(row.get("PROJETISTA"))
        records[nota] = {
            "nota": nota,
            "status_sgo": status_sgo,
            "status_material": status_material,
            "demanda": demanda,
            "area_responsavel": responsabilidade,
            "acao": acao,
            "projetista": projetista,
            "tipo_controle": sheet_name_2,
        }
        count_iop += 1
    logging.info("Planilha 2: %d registros validos", count_iop)
    logging.info("Total de registros unificados (chave unica Nota): %d", len(records))

    return list(records.values())


def login_via_browser(site_url: str) -> dict:
    """Abre Edge, usuario faz login manual, captura cookies."""
    logging.info("Abrindo navegador para login no SharePoint...")
    print("\n" + "=" * 60)
    print("LOGIN NECESSARIO")
    print("O navegador vai abrir. Faca login normalmente.")
    print("Apos chegar na pagina do SharePoint, o script continua automaticamente.")
    print("=" * 60 + "\n")

    options = EdgeOptions()
    options.add_argument("--start-maximized")
    # Usa perfil temporario para nao interferir no Edge do usuario
    driver = webdriver.Edge(options=options)

    try:
        driver.get(site_url)

        # Espera ate que a URL contenha o dominio do SharePoint (login concluido)
        parsed = urlparse(site_url)
        sp_host = parsed.hostname

        WebDriverWait(driver, 300).until(
            lambda d: sp_host in d.current_url and "login" not in d.current_url.lower()
        )
        logging.info("Login detectado. URL atual: %s", driver.current_url)

        # Captura cookies
        selenium_cookies = driver.get_cookies()

        # Salva cookies para reuso
        with open(COOKIES_PATH, "wb") as f:
            pickle.dump(selenium_cookies, f)
        logging.info("Cookies salvos em %s", COOKIES_PATH)

        return _cookies_to_session(selenium_cookies, sp_host)

    finally:
        driver.quit()


def _cookies_to_session(selenium_cookies: list, sp_host: str) -> dict:
    cookies = {}
    for c in selenium_cookies:
        cookies[c["name"]] = c["value"]
    return cookies


def get_sharepoint_session(config: dict) -> requests.Session:
    """Retorna uma sessao requests autenticada no SharePoint."""
    site_url = config["sharepoint_site_url"]
    parsed = urlparse(site_url)
    sp_host = parsed.hostname

    session = requests.Session()
    session.headers.update({
        "Accept": "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
    })

    # Tenta reusar cookies salvos
    if COOKIES_PATH.exists():
        logging.info("Carregando cookies salvos...")
        with open(COOKIES_PATH, "rb") as f:
            selenium_cookies = pickle.load(f)
        cookies = _cookies_to_session(selenium_cookies, sp_host)
        for name, value in cookies.items():
            session.cookies.set(name, value)

        # Testa se cookies ainda sao validos
        test_url = f"{site_url}/_api/web/title"
        try:
            resp = session.get(test_url, timeout=15)
            if resp.status_code == 200:
                logging.info("Cookies validos. Sessao reutilizada.")
                return session
            else:
                logging.info("Cookies expirados (status %d). Novo login necessario.", resp.status_code)
        except Exception as e:
            logging.info("Erro ao testar cookies: %s. Novo login necessario.", e)

    # Login via navegador
    cookies = login_via_browser(site_url)
    session.cookies.clear()
    for name, value in cookies.items():
        session.cookies.set(name, value)

    return session


def _list_api_url(site_url: str, list_title: str, suffix: str = "") -> str:
    encoded = quote(list_title)
    return f"{site_url}/_api/web/lists/getbytitle('{encoded}'){suffix}"


def get_request_digest(session: requests.Session, site_url: str) -> str:
    url = f"{site_url}/_api/contextinfo"
    resp = session.post(url, timeout=15)
    resp.raise_for_status()
    data = resp.json()
    return data["d"]["GetContextWebInformation"]["FormDigestValue"]


def get_list_item_type(session: requests.Session, site_url: str, list_title: str) -> str:
    url = _list_api_url(site_url, list_title, "?$select=ListItemEntityTypeFullName")
    resp = session.get(url, timeout=15)
    resp.raise_for_status()
    return resp.json()["d"]["ListItemEntityTypeFullName"]


def _read_multichoice(value) -> str:
    # MultiChoice vem como {"results": [...]} ou string simples
    if value is None:
        return ""
    if isinstance(value, dict):
        results = value.get("results", [])
        return ", ".join(str(v) for v in results) if results else ""
    return str(value).strip()


def fetch_existing_items(session: requests.Session, site_url: str, list_title: str) -> dict[str, dict]:
    logging.info("Buscando itens existentes no List '%s'...", list_title)
    existing = {}

    url = _list_api_url(site_url, list_title, "/items?$top=5000")

    while url:
        resp = session.get(url, timeout=30)
        resp.raise_for_status()
        data = resp.json()

        for item in data["d"]["results"]:
            nota_raw = item.get("Nota") or item.get("Title") or ""
            nota = str(nota_raw).strip()
            if not nota:
                continue
            existing[nota] = {
                "id": item["Id"],
                "status_sgo": str(item.get("StatusSGO") or "").strip(),
                "status_material": str(item.get("StatusMaterial") or "").strip(),
                "demanda": str(item.get("Demanda") or "").strip(),
                "area_responsavel": _read_multichoice(item.get("AreaResponsavel")),
                "acao": str(item.get("A_x00e7__x00e3_o") or "").strip(),
                "projetista": str(item.get("Projetista") or "").strip(),
                "tipo_controle": str(item.get("TipoControle") or "").strip(),
            }

        # Paginacao
        url = data["d"].get("__next")

    logging.info("Itens encontrados no List: %d", len(existing))
    return existing


def sync_to_sharepoint(session: requests.Session, site_url: str, list_title: str, records: list[dict]):
    existing = fetch_existing_items(session, site_url, list_title)
    digest = get_request_digest(session, site_url)
    list_item_type = get_list_item_type(session, site_url, list_title)

    created = 0
    updated = 0
    skipped = 0
    errors = 0

    for rec in records:
        nota = rec["nota"]
        try:
            if nota in existing:
                ex = existing[nota]
                changes = {}
                if rec["status_sgo"] != ex["status_sgo"]:
                    changes["StatusSGO"] = rec["status_sgo"]
                if rec["status_material"] != ex["status_material"]:
                    changes["StatusMaterial"] = rec["status_material"]
                if rec.get("demanda", "") and rec["demanda"] != ex.get("demanda", ""):
                    changes["Demanda"] = rec["demanda"]
                if rec.get("area_responsavel", "") and rec["area_responsavel"] != ex.get("area_responsavel", ""):
                    changes["AreaResponsavel"] = {"results": [rec["area_responsavel"]]}
                if rec.get("acao", "") and rec["acao"] != ex.get("acao", ""):
                    changes["A_x00e7__x00e3_o"] = rec["acao"]
                if rec.get("projetista", "") and rec["projetista"] != ex.get("projetista", ""):
                    changes["Projetista"] = rec["projetista"]
                if rec.get("tipo_controle", "") and rec["tipo_controle"] != ex.get("tipo_controle", ""):
                    changes["TipoControle"] = rec["tipo_controle"]

                if changes:
                    url = _list_api_url(site_url, list_title, f"/items({ex['id']})")
                    changes["__metadata"] = {"type": list_item_type}
                    headers = {
                        "X-RequestDigest": digest,
                        "IF-MATCH": "*",
                        "X-HTTP-Method": "MERGE",
                    }
                    resp = session.post(url, json=changes, headers=headers, timeout=15)
                    resp.raise_for_status()
                    updated += 1
                    logging.info("Atualizado Nota=%s campos=%s", nota, [k for k in changes if k != "__metadata"])
                else:
                    skipped += 1
            else:
                url = _list_api_url(site_url, list_title, "/items")
                body = {
                    "__metadata": {"type": list_item_type},
                    "Nota": nota,
                    "StatusSGO": rec["status_sgo"],
                    "StatusMaterial": rec["status_material"],
                }
                if rec.get("demanda"):
                    body["Demanda"] = rec["demanda"]
                if rec.get("area_responsavel"):
                    body["AreaResponsavel"] = {"results": [rec["area_responsavel"]]}
                if rec.get("acao"):
                    body["A_x00e7__x00e3_o"] = rec["acao"]
                if rec.get("projetista"):
                    body["Projetista"] = rec["projetista"]
                if rec.get("tipo_controle"):
                    body["TipoControle"] = rec["tipo_controle"]
                headers = {"X-RequestDigest": digest}
                resp = session.post(url, json=body, headers=headers, timeout=15)
                resp.raise_for_status()
                created += 1
                logging.info("Criado Nota=%s", nota)

        except Exception as e:
            errors += 1
            logging.error("Erro ao processar Nota=%s: %s", nota, e)
            # Renovar digest caso tenha expirado
            if "403" in str(e) or "expired" in str(e).lower():
                try:
                    digest = get_request_digest(session, site_url)
                    logging.info("Request digest renovado.")
                except Exception:
                    pass

    logging.info(
        "Resumo: criados=%d, atualizados=%d, ignorados=%d, erros=%d",
        created, updated, skipped, errors,
    )
    return {"created": created, "updated": updated, "skipped": skipped, "errors": errors}


def run_once():
    config = load_config()
    excel_path = config["excel_path"]
    sheet_name_1 = config["excel_sheet_1"]
    sheet_name_2 = config["excel_sheet_2"]
    site_url = config["sharepoint_site_url"]
    list_title = config["sharepoint_list_title"]

    logging.info("iniciando sync - %s", datetime.now().strftime("%H:%M:%S"))

    try:
        records = read_excel(excel_path, sheet_name_1, sheet_name_2)
    except Exception as e:
        logging.error("Falha na leitura do Excel: %s", e)
        return

    if not records:
        logging.warning("Nenhum registro encontrado no Excel. Nada a sincronizar.")
        return

    try:
        session = get_sharepoint_session(config)
    except Exception as e:
        logging.error("Falha na autenticacao SharePoint: %s", e)
        return

    try:
        sync_to_sharepoint(session, site_url, list_title, records)
    except Exception as e:
        logging.error("Falha na sincronizacao com SharePoint: %s", e)
        return

    logging.info("sync concluído - %s", datetime.now().strftime("%H:%M:%S"))


def main():
    setup_logging()
    try:
        run_once()
    except Exception as e:
        logging.error("Erro inesperado: %s", e)


if __name__ == "__main__":
    main()
