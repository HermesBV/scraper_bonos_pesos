"""
scraper_bonos_pesos.py  (v2 — con CER spread para BONCER)
==========================================================
Descarga precios de cierre de bonos soberanos en pesos argentinos
y calcula yields correctos por categoría:

  LECAP / BONCAP  →  TIR nominal anual y mensual (TEM)
  BONCER / TZX    →  spread real sobre CER (= lo que ganás POR ENCIMA de inflación)
  Duales, DL, TAMAR → TIR nominal aproximada (se documenta como tal)

FUENTES DE PRECIOS:
  1. IOL API  (requiere cuenta gratuita, recomendado)
  2. BYMA Open Data (sin login, fallback automático)

FUENTE CER:
  BCRA Principales Variables API v4.0 (pública, sin auth)
  Fallback: XLS anual del BCRA (https://www.bcra.gob.ar/pdfs/.../cerYYYY.xls)
"""

import io
import os
import time
import logging
import requests
import pandas as pd
from datetime import date, datetime, timedelta
from pathlib import Path
from dotenv import load_dotenv
import urllib3

# 1. Ignorar advertencias de SSL al usar verify=False con BYMA
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# 2. Cargar variables de entorno forzando la ruta al archivo .env local
ruta_env = Path(__file__).parent / ".env"
load_dotenv(ruta_env)

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────
# METADATA DE BONOS
# ─────────────────────────────────────────────────────────────────
BOND_METADATA = {
    # ── LECAP (tasa fija capitalizable, plazo < 1 año al emitirse) ──
    "S12S5":  {"vto": "2025-09-12", "cat": "LECAP",       "emision": "2024-09-13", "vn_orig": 1000},
    "S31O5":  {"vto": "2025-10-31", "cat": "LECAP",       "emision": "2024-10-18", "vn_orig": 1000},
    "S28N5":  {"vto": "2025-11-28", "cat": "LECAP",       "emision": "2024-11-15", "vn_orig": 1000},
    # ── BONCAP (igual mecánica, plazo > 1 año al emitirse) ──
    "T17O5":  {"vto": "2025-10-17", "cat": "BONCAP",      "emision": "2024-04-19", "vn_orig": 1000},
    "T30E6":  {"vto": "2026-01-30", "cat": "BONCAP",      "emision": "2024-07-31", "vn_orig": 1000},
    "T30J6":  {"vto": "2026-06-30", "cat": "BONCAP",      "emision": "2025-01-17", "vn_orig": 1000},
    "T15E7":  {"vto": "2027-01-15", "cat": "BONCAP",      "emision": "2025-01-29", "vn_orig": 1000},
    # ── BONCER zero-cupón (TZX) — ajustan por CER, sin pagos intermedios ──
    "TZXO5":  {"vto": "2025-10-31", "cat": "BONCER",      "emision": "2024-10-18", "vn_orig": 1000},
    "TZXO6":  {"vto": "2026-10-30", "cat": "BONCER",      "emision": "2024-10-18", "vn_orig": 1000},
    "TZXM7":  {"vto": "2027-03-31", "cat": "BONCER",      "emision": "2025-01-17", "vn_orig": 1000},
    "TZX27":  {"vto": "2027-07-20", "cat": "BONCER",      "emision": "2021-07-20", "vn_orig": 1000},
    "TZX28":  {"vto": "2028-12-31", "cat": "BONCER",      "emision": "2021-12-31", "vn_orig": 1000},
    # ── BONCER con cupón (legacy, cálculo aproximado) ──
    "TX28":   {"vto": "2028-11-03", "cat": "BONCER_cupon","emision": "2018-11-05", "vn_orig": 1},
    "PARP":   {"vto": "2038-12-31", "cat": "BONCER_cupon","emision": "2005-12-31", "vn_orig": 1},
    "CUAP":   {"vto": "2045-12-31", "cat": "BONCER_cupon","emision": "2005-12-31", "vn_orig": 1},
    # ── Duales ──
    "TTM26":  {"vto": "2026-03-20", "cat": "DUAL",        "emision": "2024-03-22", "vn_orig": 1000},
    # ── Dólar Linked ──
    "TZV25":  {"vto": "2025-06-30", "cat": "DL",          "emision": "2024-07-03", "vn_orig": 1000},
    # ── TAMAR ──
    "TAMAP":  {"vto": "2026-04-30", "cat": "TAMAR",       "emision": "2025-04-30", "vn_orig": 1000},
}


# ─────────────────────────────────────────────────────────────────
# BCRA CLIENT — serie diaria del CER
# ─────────────────────────────────────────────────────────────────
class BCRAClient:
    BCRA_API    = "https://api.bcra.gob.ar"
    CER_XLS_TPL = "https://www.bcra.gob.ar/pdfs/PublicacionesEstadisticas/cer{year}.xls"
    CER_IDS     = [27, 30, 29, 31]

    def __init__(self):
        self._cache: dict[str, float] = {}

    def fetch_rango(self, desde: date, hasta: date) -> dict[str, float]:
        result = self._fetch_api(desde, hasta)
        if not result:
            log.info("BCRA API sin resultado; usando XLS...")
            result = self._fetch_xls(desde, hasta)
        self._cache.update(result)
        return result

    def get_valor(self, fecha: date) -> float | None:
        key = fecha.isoformat()
        if key not in self._cache:
            self.fetch_rango(date(fecha.year, 1, 1), fecha)

        for delta in range(5):
            candidate = (fecha - timedelta(days=delta)).isoformat()
            if candidate in self._cache:
                return self._cache[candidate]
        return None

    def _fetch_api(self, desde: date, hasta: date) -> dict[str, float]:
        headers = {"Accept": "application/json"}
        params  = {"desde": desde.isoformat(), "hasta": hasta.isoformat(), "limit": 1000}

        for var_id in self.CER_IDS:
            try:
                url  = f"{self.BCRA_API}/estadisticas/v4.0/Monetarias/{var_id}"
                resp = requests.get(url, headers=headers, params=params, timeout=15)
                if resp.status_code != 200:
                    continue
                results = resp.json().get("results", [])
                if not results:
                    continue
                first = float(results[0].get("valor", 0))
                if not (1 < first < 1_000_000):
                    continue
                out = {r["fecha"][:10]: float(r["valor"]) for r in results if r.get("valor")}
                if out:
                    log.info(f"BCRA API CER OK — variable {var_id}, {len(out)} valores")
                    return out
            except Exception as e:
                log.debug(f"BCRA API var {var_id}: {e}")
        return {}

    def _fetch_xls(self, desde: date, hasta: date) -> dict[str, float]:
        out = {}
        for year in range(desde.year, hasta.year + 1):
            url = self.CER_XLS_TPL.format(year=year)
            try:
                resp = requests.get(url, timeout=30, headers={"User-Agent": "Mozilla/5.0"})
                resp.raise_for_status()
                df = self._parse_cer_xls(io.BytesIO(resp.content))
                if df is None:
                    continue
                for _, row in df.iterrows():
                    fecha_str = self._parse_fecha(row.iloc[0])
                    if not fecha_str:
                        continue
                    try:
                        cer_val = float(row.iloc[1])
                    except (ValueError, TypeError):
                        continue
                    if pd.isna(cer_val) or cer_val < 1:
                        continue
                    d = date.fromisoformat(fecha_str)
                    if desde <= d <= hasta:
                        out[fecha_str] = cer_val
                log.info(f"BCRA XLS {year}: {sum(1 for k in out if k.startswith(str(year)))} valores")
            except Exception as e:
                log.warning(f"BCRA XLS {year}: {e}")
        return out

    @staticmethod
    def _parse_cer_xls(raw: io.BytesIO) -> pd.DataFrame | None:
        for engine in ("xlrd", "openpyxl"):
            for skip in range(8):
                try:
                    raw.seek(0)
                    df = pd.read_excel(raw, engine=engine, header=None, skiprows=skip)
                    if df.shape[1] < 2:
                        continue
                    col1 = pd.to_numeric(df.iloc[:, 1], errors="coerce")
                    if (col1 > 1).sum() > 10:
                        return df.dropna(subset=[df.columns[0], df.columns[1]])
                except Exception:
                    pass
        return None

    @staticmethod
    def _parse_fecha(val) -> str | None:
        if isinstance(val, datetime):
            return val.date().isoformat()
        if isinstance(val, date):
            return val.isoformat()
        if isinstance(val, str):
            for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
                try:
                    return datetime.strptime(val.strip(), fmt).date().isoformat()
                except ValueError:
                    pass
        return None


# ─────────────────────────────────────────────────────────────────
# CÁLCULO DE YIELDS
# ─────────────────────────────────────────────────────────────────
def tir_zero_cupon(precio_norm: float, dias: int) -> dict:
    if dias <= 0 or precio_norm <= 0:
        return {"tir_anual": None, "tir_mensual": None}
    meses = dias / 30
    tem   = (1 / precio_norm) ** (1 / meses) - 1
    return {
        "tir_anual":   round(((1 + tem) ** 12 - 1) * 100, 4),
        "tir_mensual": round(tem * 100, 4),
    }

def spread_cer(
    precio_mercado: float,
    cer_hoy: float,
    cer_emision: float,
    vn_orig: float,
    dias: int,
) -> dict:
    if any(v <= 0 for v in [dias, cer_emision, cer_hoy, precio_mercado]):
        return {"spread_cer_anual": None, "paridad": None, "vn_ajustado": None}

    vn_adj  = vn_orig * (cer_hoy / cer_emision)
    paridad = (precio_mercado / vn_adj) * 100
    spread  = (100 / paridad) ** (365 / dias) - 1

    return {
        "spread_cer_anual": round(spread * 100, 4),
        "paridad":          round(paridad, 4),
        "vn_ajustado":      round(vn_adj, 4),
    }


# ─────────────────────────────────────────────────────────────────
# ENRIQUECER DF CON YIELDS
# ─────────────────────────────────────────────────────────────────
def enriquecer_yields(df: pd.DataFrame, bcra: BCRAClient, fecha: date) -> pd.DataFrame:
    cer_hoy = None

    rows_out = []
    for _, row in df.iterrows():
        ticker = row["ticker"]
        meta   = BOND_METADATA.get(ticker, {})
        cat    = meta.get("cat") or row.get("categoria", "OTRO")
        precio = row.get("precio_cierre")
        vto_s  = meta.get("vto") or row.get("vencimiento", "")
        emi_s  = meta.get("emision", "")
        vn_o   = meta.get("vn_orig", 1000)

        out = dict(row)
        out.update({
            "tir_anual": None, "tir_mensual": None,
            "spread_cer_anual": None, "paridad": None, "vn_ajustado": None,
            "yield_tipo": None, "yield_nota": None,
        })

        if not vto_s or not precio:
            rows_out.append(out)
            continue

        vto  = datetime.strptime(vto_s[:10], "%Y-%m-%d").date()
        dias = (vto - fecha).days

        if dias <= 0:
            out["yield_nota"] = "vencido"
            rows_out.append(out)
            continue

        if cat in ("LECAP", "BONCAP"):
            precio_norm = precio / 100 if precio < 10 else precio / vn_o
            out.update(tir_zero_cupon(precio_norm, dias))
            out["yield_tipo"] = "TIR_nominal"

        elif cat == "BONCER":
            if cer_hoy is None:
                cer_hoy = bcra.get_valor(fecha)
            cer_emi = bcra.get_valor(datetime.strptime(emi_s, "%Y-%m-%d").date()) if emi_s else None

            if cer_hoy and cer_emi:
                out.update(spread_cer(precio, cer_hoy, cer_emi, vn_o, dias))
                out["yield_tipo"] = "spread_sobre_CER"
            else:
                out["yield_tipo"] = "spread_sobre_CER"
                out["yield_nota"] = "CER no disponible — verificar conexión BCRA"

        elif cat == "BONCER_cupon":
            if cer_hoy is None:
                cer_hoy = bcra.get_valor(fecha)
            cer_emi = bcra.get_valor(datetime.strptime(emi_s, "%Y-%m-%d").date()) if emi_s else None

            if cer_hoy and cer_emi:
                out.update(spread_cer(precio, cer_hoy, cer_emi, vn_o, dias))
            out["yield_tipo"] = "spread_sobre_CER"
            out["yield_nota"] = "APROX — bono con cupones, ignorados en cálculo"

        elif cat == "DUAL":
            precio_norm = precio / vn_o
            out.update(tir_zero_cupon(precio_norm, dias))
            out["yield_tipo"] = "TIR_nominal_aprox"
            out["yield_nota"] = "dual: TIR nominal aprox, ignora componente CER"

        elif cat == "DL":
            out["yield_tipo"] = "spread_sobre_TC_oficial"
            out["yield_nota"] = "requiere expectativa de tipo de cambio oficial"

        elif cat == "TAMAR":
            out["yield_tipo"] = "spread_sobre_TAMAR"
            out["yield_nota"] = "requiere valor de TAMAR del día"

        else:
            precio_norm = precio / 100
            out.update(tir_zero_cupon(precio_norm, dias))
            out["yield_tipo"] = "TIR_nominal_aprox"

        rows_out.append(out)

    return pd.DataFrame(rows_out)


# ─────────────────────────────────────────────────────────────────
# FUENTE 1: IOL
# ─────────────────────────────────────────────────────────────────
class IOLClient:
    BASE = "https://api.invertironline.com"

    def __init__(self, usuario, password):
        self.usuario  = usuario
        self.password = password
        self._token       = None
        self._token_expiry = 0.0

    def _autenticar(self):
        # Paso 1: password grant
        resp = requests.post(
            f"{self.BASE}/token",
            data={"username": self.usuario, "password": self.password, "grant_type": "password"},
            timeout=15,
        )
        resp.raise_for_status()
        d = resp.json()

        # Paso 2: IOL exige canjear el refresh_token antes de usar la API de datos.
        # Si este paso falla se levanta excepción (no silenciamos el error).
        refresh = d.get("refresh_token")
        if not refresh:
            raise RuntimeError("IOL: la respuesta de /token no incluyó refresh_token")

        resp2 = requests.post(
            f"{self.BASE}/token",
            data={"refresh_token": refresh, "grant_type": "refresh_token"},
            timeout=15,
        )
        resp2.raise_for_status()          # si falla aquí lo veremos en el log
        d = resp2.json()

        self._token        = d["access_token"]
        self._token_expiry = time.time() + int(d.get("expires_in", 1800)) - 60
        log.info(f"IOL: autenticado OK (token expira en {int(d.get('expires_in',1800))}s)")

    def _headers(self):
        if not self._token or time.time() > self._token_expiry:
            self._autenticar()
        return {"Authorization": f"Bearer {self._token}"}

    def get_panel_titulos_publicos(self):
        # Intentar endpoint de panel completo; si devuelve 401/404 caer en cotización
        # individual por ticker conocido (más lento pero siempre funciona)
        url_panel = f"{self.BASE}/api/v2/Cotizaciones/titulospublicos/todos/argentina"
        resp = requests.get(url_panel, headers=self._headers(), timeout=20)

        if resp.ok:
            titulos = resp.json().get("titulos", [])
            log.info(f"IOL panel: {len(titulos)} títulos")
            return titulos

        log.warning(f"IOL panel: HTTP {resp.status_code} — usando cotizaciones individuales")
        return self._get_por_tickers()

    def _get_por_tickers(self) -> list:
        """
        Fallback: consulta cada ticker de BOND_METADATA por separado.
        Endpoint correcto (v2): GET /api/v2/bCBA/Titulos/{simbolo}/cotizacion
        Nota: el token de password-grant de IOL solo habilita este endpoint
        cuando el usuario tiene la API activada en su cuenta.
        """
        results = []
        first = True
        for ticker in BOND_METADATA:
            # Formato documentado en api.invertironline.com/Help
            url = f"{self.BASE}/api/v2/bCBA/Titulos/{ticker}/cotizacion"
            try:
                resp = requests.get(url, headers=self._headers(), timeout=10)
                if first:
                    # Log diagnóstico del primer intento para detectar problemas de permisos
                    log.info(f"IOL individual diagnóstico: {ticker} → HTTP {resp.status_code}")
                    if resp.status_code == 401:
                        log.error("IOL: 401 en cotización individual — verificar que la API esté habilitada en tu cuenta IOL (invertironline.com → Mi cuenta → API)")
                        break
                    first = False
                if resp.status_code == 404:
                    log.debug(f"IOL {ticker}: no encontrado en bCBA")
                    continue
                if not resp.ok:
                    log.debug(f"IOL {ticker}: HTTP {resp.status_code}")
                    continue
                data = resp.json()
                # Normalizar campo simbolo por si la respuesta no lo trae
                if "simbolo" not in data:
                    data["simbolo"] = ticker
                if data.get("ultimoPrecio") or data.get("ultimoCierre") or data.get("cierreAnterior"):
                    results.append(data)
                    log.debug(f"IOL individual OK: {ticker} @ {data.get('ultimoPrecio') or data.get('cierreAnterior')}")
            except Exception as e:
                log.debug(f"IOL individual {ticker}: {e}")
        log.info(f"IOL individual: {len(results)} tickers obtenidos")
        return results


def fetch_iol(usuario: str, password: str, fecha: date) -> pd.DataFrame:
    client = IOLClient(usuario, password)
    panel  = client.get_panel_titulos_publicos()
    rows   = []
    for t in panel:
        ticker = t.get("simbolo", "")
        moneda = (t.get("moneda") or "").upper()
        if moneda not in ("ARS", "PESOS", ""):
            continue
        precio = t.get("ultimoCierre") or t.get("ultimoPrecio")
        if not precio:
            continue
        meta = BOND_METADATA.get(ticker, {})
        rows.append({
            "fecha":         fecha.isoformat(),
            "ticker":        ticker,
            "descripcion":   t.get("descripcion", ""),
            "categoria":     meta.get("cat", "OTRO"),
            "precio_cierre": float(precio),
            "vencimiento":   meta.get("vto", ""),
            "fuente":        "IOL",
        })
    return pd.DataFrame(rows)


# ─────────────────────────────────────────────────────────────────
# FUENTE 2: BYMA Open
# ─────────────────────────────────────────────────────────────────
_BYMA_H = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
    "Accept":     "application/json, text/plain, */*",
    "Origin":     "https://open.bymadata.com.ar",
    "Referer":    "https://open.bymadata.com.ar/",
}
# Endpoints originales de BYMA (pueden redirigir a OAuth interno desde ~2025)
_BYMA_ENDPOINTS = {
    "titulos_publicos": "https://open.bymadata.com.ar/vanoms-be-core/rest/api/bymadata/free/bnown/titulos-publicos",
    "letras":           "https://open.bymadata.com.ar/vanoms-be-core/rest/api/bymadata/free/bnown/letras-tesoro",
}


def _fetch_byma_raw(fecha: date) -> list:
    """
    Intenta los endpoints BYMA sin seguir redirects.
    BYMA redirige a un servidor OAuth interno (open-bymadata03.bymadata.com.ar)
    que no resuelve en DNS público; allow_redirects=False evita el error de red.
    """
    raw = []
    for nombre, url in _BYMA_ENDPOINTS.items():
        try:
            resp = requests.get(
                url, headers=_BYMA_H, timeout=20, verify=False,
                allow_redirects=False,   # ← clave: no seguir el redirect a OAuth interno
            )
            if resp.status_code in (301, 302, 307, 308):
                destino = resp.headers.get("Location", "—")
                log.warning(f"BYMA {nombre}: redirige a {destino} — endpoint requiere auth, skip")
                continue
            if resp.status_code in (401, 403):
                log.warning(f"BYMA {nombre}: HTTP {resp.status_code} — requiere auth, skip")
                continue
            resp.raise_for_status()
            data  = resp.json()
            items = data if isinstance(data, list) else data.get("data", data.get("titulos", []))
            if items:
                log.info(f"BYMA {nombre}: {len(items)} ítems")
                raw.extend(items)
        except Exception as e:
            log.warning(f"BYMA {nombre}: {e}")
    return raw


def _precio_str(val) -> float | None:
    """Convierte strings de precio como '1.234,56' o '1234.56' a float."""
    if val is None:
        return None
    try:
        return float(str(val).replace(".", "").replace(",", "."))
    except (ValueError, TypeError):
        try:
            return float(str(val).replace(",", ""))
        except (ValueError, TypeError):
            return None


def _fetch_ambito_raw() -> list:
    """
    Fallback 1: Ambito Financiero — endpoint JSON público de bonos en pesos.
    URL correcta: un solo slash entre dominio y path.
    """
    url = "https://mercados.ambito.com/bonos/nacionales-en-pesos/listado"
    try:
        resp = requests.get(
            url, timeout=20,
            headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
                "Accept": "application/json, */*",
                "Referer": "https://www.ambito.com/",
            },
        )
        resp.raise_for_status()
        data  = resp.json()
        items = data if isinstance(data, list) else data.get("data", [])
        normalized = []
        for item in items:
            sym = (item.get("simbolo") or item.get("symbol") or
                   item.get("codigo") or "").strip().upper()
            if not sym:
                continue
            precio = _precio_str(
                item.get("ultimo") or item.get("ultimoPrecio") or
                item.get("cierre") or item.get("precioUltimo")
            )
            if precio is None:
                continue
            normalized.append({
                "simbolo":      sym,
                "ultimoPrecio": precio,
                "descripcion":  item.get("descripcion") or item.get("nombre") or "",
            })
        log.info(f"Ambito fallback: {len(normalized)} ítems")
        return normalized
    except Exception as e:
        log.warning(f"Ambito fallback: {e}")
        return []


def _fetch_rava_raw() -> list:
    """
    Fallback 2: Rava Bursátil — feed JSON individual por ticker conocido.
    Endpoint: https://www.rava.com/feed/ticker.php?ticker={ticker}
    Retorna JSON con ultimoPrecio, cierreAnterior, etc.
    Solo consulta los tickers de BOND_METADATA para no hacer demasiadas requests.
    """
    results = []
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})

    for ticker in BOND_METADATA:
        url = f"https://www.rava.com/feed/ticker.php?ticker={ticker}"
        try:
            resp = session.get(url, timeout=8)
            if not resp.ok:
                continue
            data = resp.json()
            precio = _precio_str(
                data.get("ultimoPrecio") or data.get("ultimo") or
                data.get("cierreAnterior") or data.get("cierre")
            )
            if precio is None or precio <= 0:
                continue
            results.append({
                "simbolo":      ticker,
                "ultimoPrecio": precio,
                "descripcion":  data.get("nombre") or data.get("descripcion") or "",
            })
            log.debug(f"Rava {ticker}: {precio}")
        except Exception as e:
            log.debug(f"Rava {ticker}: {e}")

    log.info(f"Rava fallback: {len(results)} tickers obtenidos")
    return results


def fetch_byma(fecha: date) -> pd.DataFrame:
    raw = _fetch_byma_raw(fecha)

    if not raw:
        log.warning("BYMA sin datos — intentando fallback Ambito...")
        raw = _fetch_ambito_raw()

    if not raw:
        log.warning("Ambito sin datos — intentando fallback Rava (por ticker)...")
        raw = _fetch_rava_raw()

    if not raw:
        return pd.DataFrame()

    rows, visto = [], set()
    for item in raw:
        ticker = (
            item.get("simbolo") or item.get("symbol") or
            item.get("ticker") or item.get("Simbolo") or ""
        ).strip().upper()
        if not ticker or ticker in visto:
            continue
        visto.add(ticker)
        precio = (
            item.get("ultimoPrecio") or item.get("ultimo") or
            item.get("precioUltimo") or item.get("close") or
            item.get("Cierre") or item.get("UltimoPrecio")
        )
        if not precio:
            continue
        meta = BOND_METADATA.get(ticker, {})
        rows.append({
            "fecha":         fecha.isoformat(),
            "ticker":        ticker,
            "descripcion":   item.get("descripcion", item.get("name", item.get("Descripcion", ""))),
            "categoria":     meta.get("cat", "OTRO"),
            "precio_cierre": float(precio),
            "vencimiento":   meta.get("vto", item.get("fechaVencimiento", "")),
            "fuente":        "BYMA/IAMC",
        })
    return pd.DataFrame(rows)


# ─────────────────────────────────────────────────────────────────
# GUARDAR CSV
# ─────────────────────────────────────────────────────────────────
COLS_SALIDA = [
    "fecha", "ticker", "descripcion", "categoria", "precio_cierre",
    "vencimiento", "dias_al_vencimiento", "yield_tipo",
    "tir_anual", "tir_mensual",
    "spread_cer_anual", "paridad", "vn_ajustado",
    "yield_nota", "fuente",
]

def guardar_csv(df: pd.DataFrame, directorio: str = ".") -> str:
    if df.empty:
        return ""
    ruta = os.path.join(directorio, f"bonos_pesos_{df['fecha'].iloc[0]}.csv")
    cols = [c for c in COLS_SALIDA if c in df.columns]
    df[cols].to_csv(ruta, index=False, encoding="utf-8-sig")
    log.info(f"Guardado: {ruta} ({len(df)} filas)")
    return ruta


# ─────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────
def main():
    fecha_hoy = date.today()

    # 1. Precios
    df = pd.DataFrame()
    iol_u = os.environ.get("IOL_USUARIO", "")
    iol_p = os.environ.get("IOL_PASSWORD", "")

    if iol_u and iol_p:
        try:
            df = fetch_iol(iol_u, iol_p, fecha_hoy)
        except Exception as e:
            log.error(f"IOL: {e}")

    if df.empty:
        df = fetch_byma(fecha_hoy)

    if df.empty:
        log.error("Sin datos de precios.")
        return

    # 2. CER
    bcra = BCRAClient()
    log.info("Descargando CER BCRA (desde 2018)...")
    bcra.fetch_rango(date(2018, 1, 1), fecha_hoy)

    # 3. Días al vencimiento
    df["dias_al_vencimiento"] = df["vencimiento"].apply(
        lambda v: (datetime.strptime(str(v)[:10], "%Y-%m-%d").date() - fecha_hoy).days
        if v else None
    )

    # 4. Yields
    df = enriquecer_yields(df, bcra, fecha_hoy)

    # 5. Imprimir resumen
    SEP = "═" * 82
    print(f"\n{SEP}")
    print(f"  Bonos en pesos — {fecha_hoy}  ({len(df)} instrumentos)")
    print(SEP)
    print(f"{'Ticker':<10} {'Cat':<14} {'Precio':>10}  {'Yield':>28}  {'Días':>6}")
    print("─" * 82)

    for _, r in df.sort_values(["categoria", "ticker"]).iterrows():
        tipo = r.get("yield_tipo", "")
        if tipo == "TIR_nominal" and pd.notna(r.get("tir_anual")):
            y = f"TIR {r['tir_anual']:.2f}% ({r['tir_mensual']:.3f}% TEM)"
        elif "CER" in str(tipo) and pd.notna(r.get("spread_cer_anual")):
            y = f"CER+{r['spread_cer_anual']:.2f}%  paridad={r['paridad']:.1f}%"
        elif pd.notna(r.get("tir_anual")):
            y = f"TIR~{r['tir_anual']:.2f}% (aprox)"
        else:
            y = r.get("yield_nota", "—") or "—"

        dias = str(int(r["dias_al_vencimiento"])) if pd.notna(r.get("dias_al_vencimiento")) else "—"
        print(f"{r['ticker']:<10} {r['categoria']:<14} {r['precio_cierre']:>10.4f}  {y:>28}  {dias:>6}")

    ruta = guardar_csv(df)
    print(f"\n✓ {ruta}\n")


if __name__ == "__main__":
    main()