#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Bot Anticuamiento NC – Generación de Solicitud
==============================================
Versión : 1.0.0  |  Fecha: 2026-06-22

Flujo principal:
    1. Localizar y leer el correo (.msg / .eml) desde Inputs/
    2. Extraer metadata, cuerpo y adjuntos del correo
    3. Guardar adjuntos en Temp (xml y pdf) su contraparte de cada uno
    4. Identificar números de acuerdo mencionados en el cuerpo
    5. Parsear adjuntos XML (UBL 2.1 / SUNAT) usando nodos/XPath de config.xml
    6. Cargar y validar el archivo de Cierre (Cierre_*.xlsx)
    7. Cargar y validar el archivo de Tipo de Cambio (Tipo Cambio.xlsx)
    8. Convertir importes a PEN y asignar NCs a acuerdos de forma secuencial (FIFO)
    9. Validar cuadre contra saldos del cierre (tolerancia menor igual 10 PEN)
    10. Generar resultado estructurado en JSON y Excel → Outputs/

Códigos de observación:
  OBS-01  Sin adjuntos XML/PDF procesables o estructura no reconocida
  OBS-02  Sin números de acuerdo identificados en el cuerpo del correo
  OBS-03  Notas de crédito con saldo sin aplicar (excedente remanente)
  OBS-04  Acuerdos con saldo pendiente (NCs insuficientes para cubrirlos)
  OBS-05  Cuadre fuera de tolerancia configurable (menor igual 10 PEN por defecto)

Instalación de dependencias:
    pip install extract-msg lxml pandas openpyxl
"""
from __future__ import annotations

import email as _email_lib
import json
import logging
import os
import re
import shutil
import sys
import unicodedata
import xml.etree.ElementTree as _cfg_et   # parseo de config.xml (stdlib, sin lxml)
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from email import policy as _epolicy
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

# from backups.main4 import preparar_temp_directorios

# ─── Dependencias externas ────────────────────────────────────────────────────
try:
    import extract_msg          # pip install extract-msg
    _HAS_EXTRACT_MSG = True
except ImportError:
    _HAS_EXTRACT_MSG = False

try:
    from lxml import etree      # pip install lxml
    _HAS_LXML = True
except ImportError:
    import xml.etree.ElementTree as etree   # type: ignore[no-redef]
    _HAS_LXML = False

try:
    import pandas as pd         # pip install pandas openpyxl
    import openpyxl             # noqa: F401
    _HAS_PANDAS = True
except ImportError:
    _HAS_PANDAS = False



# ═══════════════════════════════════════════════════════════════════════════════
# § 1  CONFIGURACIÓN  (todos los parámetros ajustables están aquí)
# ═══════════════════════════════════════════════════════════════════════════════
SCRIPT_DIR = Path(__file__).resolve().parent

# Único parámetro de arranque: ruta del Config.xml.
# Recomendado: pasarlo desde el .bat/PAD. Ej.: python main.py "%~dp0Config.xml"
CONFIG_PATH: Optional[Path] = None

# Valores operativos cargados obligatoriamente desde Config.xml.
BASE_DIR: Path = Path()
INPUTS_DIR: Path = Path()
OUTPUTS_DIR: Path = Path()
LOGS_DIR: Path = Path()
TEMP_DIR: Path = Path()

CIERRE_GLOB: str = ""
TIPO_CAMBIO_PATH: Path = Path()
TOLERANCIA_PEN_SALDO_NC: Decimal = Decimal("0.00")
MONEDA_BASE: str = ""

TC_COL_FECHA: str = ""
TC_COL_MONEDA: str = ""
TC_COL_TC_PEN: str = ""

CIERRE_COL_MAP: Dict[str, List[str]] = {}
XML_NS: Dict[str, str] = {}
XML_XPATHS: Dict[str, List[str]] = {}
ACUERDO_CFG: Dict[str, str] = {}
FALLA_CFG: Dict[str, Any] = {}
OBS_CFG: Dict[str, Dict[str, Any]] = {}
MONEDA_ALIAS: Dict[str, str] = {}


def _parse_bool(text: Optional[str], default: bool = False) -> bool:
    if text is None:
        return default
    return str(text).strip().lower() in {"1", "true", "si", "sí", "yes", "y"}


def _split_pipe(text: Optional[str]) -> List[str]:
    if not text:
        return []
    return [p.strip() for p in str(text).split("|") if p.strip()]


def resolve_config_path() -> Path:
    """
    Obtiene la ruta del Config.xml.

    Orden de búsqueda:
    1. Variable de entorno RPA_CONFIG_PATH, si existe.
    2. Config.xml ubicado en la misma carpeta que main.py.
    """
    env_path = os.environ.get("RPA_CONFIG_PATH", "").strip()
    if env_path:
        return Path(env_path).expanduser().resolve()

    return SCRIPT_DIR / "Config.xml"


def _required_text(parent: Any, tag: str, ctx: str) -> str:
    value = (parent.findtext(tag) or "").strip()
    if not value:
        raise BotError(f"Config.xml incompleto: falta {ctx}/{tag}", "ERR-CONFIG")
    return value


def _resolve_config_path(value: str, base_dir: Path) -> Path:
    p = Path(str(value).strip()).expanduser()
    return p if p.is_absolute() else base_dir / p


def _load_required_section(root: Any, section: str) -> Any:
    node = root.find(section)
    if node is None:
        raise BotError(f"Config.xml incompleto: falta sección <{section}>", "ERR-CONFIG")
    return node


def load_runtime_config(path: Path) -> None:
    """Carga toda la configuración operativa desde Config.xml. No usa defaults de negocio."""
    global CONFIG_PATH, BASE_DIR, INPUTS_DIR, OUTPUTS_DIR, LOGS_DIR, TEMP_DIR
    global CIERRE_GLOB, TIPO_CAMBIO_PATH, TOLERANCIA_PEN_SALDO_NC, MONEDA_BASE
    global TC_COL_FECHA, TC_COL_MONEDA, TC_COL_TC_PEN
    global CIERRE_COL_MAP, XML_NS, XML_XPATHS, ACUERDO_CFG, FALLA_CFG, OBS_CFG, MONEDA_ALIAS

    CONFIG_PATH = Path(path).expanduser().resolve()
    if not CONFIG_PATH.exists():
        raise BotError(f"No se encontró el archivo de configuración: {CONFIG_PATH}", "ERR-CONFIG")

    try:
        root = _cfg_et.parse(CONFIG_PATH).getroot()
    except Exception as exc:
        raise BotError(f"No se pudo leer Config.xml: {exc}", "ERR-CONFIG") from exc

    if root.tag != "config":
        raise BotError("Config.xml no tiene la raíz esperada <config>", "ERR-CONFIG")

    paths = _load_required_section(root, "paths")
    base_raw = _required_text(paths, "base_dir", "paths")
    base_path = Path(base_raw).expanduser()
    BASE_DIR = base_path.resolve() if base_path.is_absolute() else (SCRIPT_DIR / base_path).resolve()
    INPUTS_DIR = _resolve_config_path(_required_text(paths, "inputs_dir", "paths"), BASE_DIR)
    OUTPUTS_DIR = _resolve_config_path(_required_text(paths, "outputs_dir", "paths"), BASE_DIR)
    LOGS_DIR = _resolve_config_path(_required_text(paths, "logs_dir", "paths"), BASE_DIR)
    TEMP_DIR = _resolve_config_path(_required_text(paths, "temp_dir", "paths"), BASE_DIR)

    general = _load_required_section(root, "general")
    TOLERANCIA_PEN_SALDO_NC = parse_decimal(_required_text(general, "tolerancia_pen_saldo_nc", "general")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    MONEDA_BASE = normalize_moneda(_required_text(general, "moneda_base", "general"))
    CIERRE_GLOB = _required_text(general, "cierre_patron", "general")
    TIPO_CAMBIO_PATH = INPUTS_DIR / _required_text(general, "tipo_cambio_archivo", "general")

    tc = _load_required_section(root, "tipo_cambio")
    TC_COL_FECHA = _required_text(tc, "columna_fecha", "tipo_cambio")
    TC_COL_MONEDA = _required_text(tc, "columna_moneda", "tipo_cambio")
    TC_COL_TC_PEN = _required_text(tc, "columna_tc", "tipo_cambio")

    cc = _load_required_section(root, "cierre_columnas")
    CIERRE_COL_MAP = {}
    for col in cc.findall("columna"):
        campo = (col.attrib.get("campo") or "").strip()
        aliases = _split_pipe(col.text)
        if not campo or not aliases:
            raise BotError("Config.xml: <cierre_columnas> contiene una columna sin campo o alias", "ERR-CONFIG")
        CIERRE_COL_MAP[campo] = aliases
    if not CIERRE_COL_MAP:
        raise BotError("Config.xml: <cierre_columnas> no tiene columnas configuradas", "ERR-CONFIG")

    xn = _load_required_section(root, "xml_namespaces")
    XML_NS = {}
    for ns in xn.findall("ns"):
        prefix = (ns.attrib.get("prefix") or "").strip()
        uri = (ns.text or "").strip()
        if not prefix or not uri:
            raise BotError("Config.xml: <xml_namespaces> contiene un namespace incompleto", "ERR-CONFIG")
        XML_NS[prefix] = uri
    if not XML_NS:
        raise BotError("Config.xml: <xml_namespaces> no tiene namespaces configurados", "ERR-CONFIG")

    xx = _load_required_section(root, "xml_xpaths")
    XML_XPATHS = {}
    for campo in xx.findall("campo"):
        nombre = (campo.attrib.get("nombre") or "").strip()
        rutas = [(xp.text or "").strip() for xp in campo.findall("xpath") if (xp.text or "").strip()]
        if not nombre or not rutas:
            raise BotError("Config.xml: <xml_xpaths> contiene un campo sin nombre o sin xpath", "ERR-CONFIG")
        XML_XPATHS[nombre] = rutas
    if not XML_XPATHS:
        raise BotError("Config.xml: <xml_xpaths> no tiene xpaths configurados", "ERR-CONFIG")

    acuerdos = _load_required_section(root, "acuerdos")
    ACUERDO_CFG = {
        # "bloque_acuerdos_regex": _required_text(acuerdos, "bloque_acuerdos_regex", "acuerdos"),
        # "acuerdo_regex": _required_text(acuerdos, "acuerdo_regex", "acuerdos"),
        "acuerdos_nro_caracteres": _required_text(acuerdos, "acuerdos_nro_caracteres", "acuerdos"),
        # Reglas de control del flujo. Se dejan en Config.xml para no duplicar configuración en el código.
        # "detener_si_sin_acuerdos": _parse_bool(acuerdos.findtext("detener_si_sin_acuerdos"), True),
        # "detener_si_acuerdos_no_en_cierre": _parse_bool(acuerdos.findtext("detener_si_acuerdos_no_en_cierre"), True),
    }

    fc = _load_required_section(root, "fallas_criticas")
    FALLA_CFG = {
        "detener_si_falta_pdf": _parse_bool(_required_text(fc, "detener_si_falta_pdf", "fallas_criticas")),
        "detener_si_falta_mail_sustento": _parse_bool(_required_text(fc, "detener_si_falta_mail_sustento", "fallas_criticas")),
        "detener_si_xml_corrupto": _parse_bool(_required_text(fc, "detener_si_xml_corrupto", "fallas_criticas")),
        "detener_si_xml_incompleto": _parse_bool(_required_text(fc, "detener_si_xml_incompleto", "fallas_criticas")),
        "detener_si_sin_xml": _parse_bool(_required_text(fc, "detener_si_sin_xml", "fallas_criticas")),
        "campos_xml_requeridos": _split_pipe(_required_text(fc, "campos_xml_requeridos", "fallas_criticas")),
        "carpeta_nc": _required_text(fc, "carpeta_nc", "fallas_criticas"),
        "carpeta_mail_sustento": _required_text(fc, "carpeta_mail_sustento", "fallas_criticas"),
    }
    if not FALLA_CFG["campos_xml_requeridos"]:
        raise BotError("Config.xml: fallas_criticas/campos_xml_requeridos no puede estar vacío", "ERR-CONFIG")

    obs_root = _load_required_section(root, "observaciones")
    OBS_CFG = {}
    for obs in obs_root.findall("obs"):
        codigo = (obs.attrib.get("codigo") or "").strip().upper()
        descripcion = (obs.findtext("descripcion") or "").strip()
        envia_excel = _parse_bool(obs.attrib.get("envia_excel"), False)
        if not codigo or not descripcion:
            raise BotError("Config.xml: <observaciones> contiene un código sin descripción", "ERR-CONFIG")
        OBS_CFG[codigo] = {"descripcion": descripcion, "envia_excel": envia_excel}
    if not OBS_CFG:
        raise BotError("Config.xml: no hay observaciones configuradas", "ERR-CONFIG")

    moneda_alias_root = _load_required_section(root, "moneda_aliases")
    MONEDA_ALIAS = {}
    for alias in moneda_alias_root.findall("alias"):
        origen = (alias.attrib.get("valor") or "").strip().upper()
        destino = (alias.attrib.get("codigo") or "").strip().upper()
        if not origen or not destino:
            raise BotError("Config.xml: <moneda_aliases> contiene un alias incompleto", "ERR-CONFIG")
        MONEDA_ALIAS[origen] = destino

    faltan_xpaths = _validar_xpaths_configurados()
    if faltan_xpaths:
        raise BotError(f"Config.xml inconsistente: campos requeridos sin XPath configurado: {', '.join(faltan_xpaths)}", "ERR-CONFIG")

    logger.info("Config cargada desde %s | base=%s | tolerancia=%s | moneda_base=%s", CONFIG_PATH, BASE_DIR, TOLERANCIA_PEN_SALDO_NC, MONEDA_BASE)


def _sanitize_filename(name: str) -> str:
    cleaned = re.sub(r"[\\/:*?\"<>|]+", "_", str(name)).strip()
    return cleaned or "archivo_sin_nombre"


def limpiar_contenido_directorio(temp_dir: Path) -> Path:
    """Reinicia completamente Temp y deja lista la raíz para guardar XML/PDF."""
    if temp_dir.exists():
        shutil.rmtree(temp_dir)
    temp_dir.mkdir(parents=True, exist_ok=True)
    return temp_dir


def exportar_adjuntos_a_temp(adjuntos: List[Tuple[str, bytes]]) -> Dict[str, List[Path]]:
    """
    Limpia Temp y guarda únicamente adjuntos XML/PDF en la raíz de Temp.
    No extrae correo de sustento, imágenes ni otros archivos.
    """
    temp_root = TEMP_DIR

    out: Dict[str, List[Path]] = {
        "xml": [],
        "pdf": [],
        "ignorados": [],
    }

    for nombre, data in adjuntos:
        ext = Path(nombre).suffix.lower()
        if ext not in {".xml", ".pdf"}:
            out["ignorados"].append(Path(nombre))
            continue

        target = temp_root / _sanitize_filename(nombre)
        target.write_bytes(data or b"")
        out[ext.replace(".", "")].append(target)

    logger.info(
        "Adjuntos exportados a Temp raíz: XML=%d | PDF=%d | Ignorados=%d",
        len(out["xml"]), len(out["pdf"]), len(out["ignorados"]),
    )
    return out


# ═══════════════════════════════════════════════════════════════════════════════
# § 2  EXCEPCIONES PERSONALIZADAS
# ═══════════════════════════════════════════════════════════════════════════════
class BotError(Exception):
    """Error base del bot; todos llevan un código identificador."""
    def __init__(self, mensaje: str, codigo: str = "ERR-00") -> None:
        super().__init__(mensaje)
        self.codigo = codigo


class MontoInvalidoError(BotError):
    def __init__(self, msg: str) -> None:
        super().__init__(msg, "ERR-MONTO")


class FechaInvalidaError(BotError):
    def __init__(self, msg: str) -> None:
        super().__init__(msg, "ERR-DATE")


class MonedaSinTipoCambioError(BotError):
    def __init__(self, msg: str) -> None:
        super().__init__(msg, "ERR-TC")


# ═══════════════════════════════════════════════════════════════════════════════
# § 3  DATACLASSES  (estructuras de datos del dominio)
# ═══════════════════════════════════════════════════════════════════════════════
@dataclass
class EmailMeta:
    ruta_archivo:  str
    tipo:          str                           # "MSG" | "EML"
    remitente:     str
    asunto:        str
    fecha_correo:  str
    cuerpo_texto:  str
    adjuntos:      List[Tuple[str, bytes]] = field(default_factory=list)


@dataclass
class NotaCredito:
    nombre_archivo:    str
    fuente:            str                       # "XML" | "PDF"
    serie_correlativo: str
    fecha_emision:     date
    moneda:            str
    ruc:               str
    proveedor:         str
    factura_asociada:  str
    fecha_factura_asociada: Optional[date]
    importe_total:     Decimal
    error:             Optional[str] = None


@dataclass
class Acuerdo:
    numero:     str
    proveedor:  str
    moneda:     str
    linea:      str
    sub_linea:  str
    saldo:      Decimal                           # en moneda del acuerdo
    ruc:        str = ""                          # RUC/BP del proveedor, usado para distribuir por proveedor/RUC
    linea_desc: str = ""                          # Descripción de línea para formato final: LINEA - LINEA DESC


@dataclass
class AplicacionNC:
    # Identificación de la NC
    nc_nombre:            str
    nc_serie:             str
    nc_ruc:               str
    nc_proveedor:         str
    nc_moneda:            str
    nc_fecha:             str
    nc_factura_ref:       str
    nc_factura_ref_fecha: str
    nc_importe_original:  Decimal               # en moneda original de la NC
    nc_tipo_cambio:       Decimal               # TC usado para conversión
    nc_importe_pen:       Decimal               # importe total de la NC en PEN
    # Identificación del acuerdo
    acuerdo_numero:       str
    acuerdo_proveedor:    str
    acuerdo_moneda:       str
    acuerdo_linea:        str
    acuerdo_linea_desc:   str
    acuerdo_sub_linea:    str
    acuerdo_saldo_pen:    Decimal               # saldo del acuerdo antes de esta app
    # Resultado de la aplicación
    monto_aplicado_pen:   Decimal               # monto efectivamente aplicado (PEN)
    tipo_cobertura:       str                   # TOTAL | PARCIAL | MÚLTIPLE
    saldo_pendiente_nc_pen: Decimal             # saldo de NC restante tras esta app
    excedente_pen:        Decimal               # exceso de NC sobre saldo acuerdo


@dataclass
class Observacion:
    codigo:      str
    descripcion: str
    detalle:     str = ""




def get_obs_descripcion(codigo: str) -> str:
    """Retorna la descripción oficial de la observación según Config.xml."""
    codigo = str(codigo).strip().upper()
    cfg = OBS_CFG.get(codigo)
    if not cfg:
        raise BotError(f"El código de observación {codigo} no está configurado en Config.xml", "ERR-CONFIG")
    return str(cfg.get("descripcion") or "").strip()


def build_observacion(codigo: str, detalle: str = "") -> Observacion:
    """Crea una observación usando siempre la descripción configurada por código."""
    return Observacion(
        codigo=str(codigo).strip().upper(),
        descripcion=get_obs_descripcion(codigo),
        detalle=str(detalle or "").strip(),
    )

@dataclass
class ResultadoProceso:
    estado:                  str               # CONCLUIDO | OBSERVADO
    fecha_ejecucion:         str
    correo_origen:           str
    acuerdos_identificados:  List[str]
    ncs_procesadas:          List[dict]
    aplicaciones:            List[dict]
    observaciones:           List[dict]
    resumen:                 dict
    detalle_tecnico:         dict


# ═══════════════════════════════════════════════════════════════════════════════
# § 4  LOGGING
# ═══════════════════════════════════════════════════════════════════════════════
logger = logging.getLogger("anticuamiento_nc")


def setup_logging() -> None:
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = LOGS_DIR / f"anticuamiento_nc_{ts}.log"

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)-8s] %(funcName)-25s %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(fmt)
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(fmt)

    logger.setLevel(logging.DEBUG)
    logger.addHandler(fh)
    logger.addHandler(ch)
    logger.info("Log iniciado: %s", log_path.name)


# ═══════════════════════════════════════════════════════════════════════════════
# § 5  FUNCIONES AUXILIARES / NORMALIZACIÓN
# ═══════════════════════════════════════════════════════════════════════════════

def normalize_col(name: Any) -> str:
    """
    Normaliza nombre de columna:
    minúsculas → sin acentos → espacios/guiones → espacio único.
    """
    s = str(name).strip().lower()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    s = re.sub(r"[\s_\-]+", " ", s).strip()
    return s


def parse_decimal(value: Any) -> Decimal:
    """Convierte str/float/int a Decimal con manejo de separadores de miles."""
    if isinstance(value, Decimal):
        return value
    s = str(value).strip()
    # Eliminar símbolo de moneda y espacios
    s = re.sub(r"[^\d,.\-]", "", s)
    # Si hay dos puntos (ej: 1.234.567,89) normalizar
    if s.count(".") > 1:
        idx = s.rfind(".")
        s = s[:idx].replace(".", "") + s[idx:]
    # Si coma es separador decimal (ej: 1.234,56)
    if "," in s and "." in s and s.rfind(",") > s.rfind("."):
        s = s.replace(".", "").replace(",", ".")
    elif "," in s and "." not in s:
        s = s.replace(",", ".")
    else:
        s = s.replace(",", "")
    if not s or s == "-":
        raise MontoInvalidoError(f"Valor vacío o inválido: '{value}'")
    try:
        return Decimal(s)
    except InvalidOperation:
        raise MontoInvalidoError(f"No se pudo convertir a Decimal: '{value}'") from None


def parse_date_flexible(value: Any) -> date:
    """Parsea fechas en múltiples formatos comunes y retorna date."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value).strip()
    for fmt in (
        "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y",
        "%Y/%m/%d", "%m/%d/%Y", "%d/%m/%y", "%d-%m-%y",
    ):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise FechaInvalidaError(f"Formato de fecha no reconocido: '{value}'")


def normalize_moneda(raw: str) -> str:
    """Normaliza representaciones de moneda usando aliases configurados en Config.xml."""
    m = str(raw).strip().upper()
    return MONEDA_ALIAS.get(m, m)


def normalize_match_key(value: Any) -> str:
    """Normaliza RUC/proveedor para cruces robustos sin acentos ni espacios dobles."""
    s = str(value or "").strip().upper()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    s = re.sub(r"[^A-Z0-9]", "", s)
    return s

def format_linea_final(linea: Any, linea_desc: Any = "") -> str:
    """
    Retorna el valor final de LINEA para las salidas de carga.

    Formato esperado:
      J11 - ELECTRO HOGAR

    Si no existe LINEA DESC, mantiene solo LINEA para no forzar un separador vacío.
    """
    linea_value = str(linea or "").strip()
    linea_desc_value = str(linea_desc or "").strip()
    if linea_value and linea_desc_value:
        return f"{linea_value} - {linea_desc_value}"
    return linea_value or linea_desc_value


def acuerdo_match_key(ac: "Acuerdo") -> str:
    """Clave principal de distribución: RUC/BP; fallback: proveedor normalizado."""
    return normalize_match_key(ac.ruc) or normalize_match_key(ac.proveedor)

def nc_match_key(nc: "NotaCredito") -> str:
    """Clave principal de distribución para NC: RUC; fallback: proveedor normalizado."""
    return normalize_match_key(nc.ruc) or normalize_match_key(nc.proveedor)


def _json_default(obj: Any) -> Any:
    """Serializador JSON para tipos Decimal y date."""
    if isinstance(obj, Decimal):
        return str(obj)
    if isinstance(obj, date):
        return obj.isoformat()
    raise TypeError(f"Tipo no serializable: {type(obj)}")


def _safe_asdict(dc: Any) -> dict:
    """Convierte dataclass a dict convirtiendo Decimal/date a str."""
    raw = asdict(dc)

    def _convert(obj: Any) -> Any:
        if isinstance(obj, Decimal):
            return str(obj)
        if isinstance(obj, date):
            return obj.isoformat()
        if isinstance(obj, dict):
            return {k: _convert(v) for k, v in obj.items()}
        if isinstance(obj, list):
            return [_convert(i) for i in obj]
        return obj

    return _convert(raw)


# ═══════════════════════════════════════════════════════════════════════════════
# § 6  LECTURA DE CORREO ELECTRÓNICO
# ═══════════════════════════════════════════════════════════════════════════════

def find_correo_file(inputs_dir: Path) -> Path:
    """Localiza el primer archivo .msg o .eml en la carpeta Inputs."""
    for ext in ("*.msg", "*.eml"):
        files = sorted(inputs_dir.glob(ext))
        if files:
            logger.info("Archivos de correo encontrados (%s): %s", ext, [f.name for f in files])
            return files[0]
    raise BotError(
        f"No se encontró ningún archivo .msg/.eml en '{inputs_dir}'",
        "ERR-FILE",
    )


def read_msg_file(path: Path) -> EmailMeta:
    """Lee un archivo .msg usando la librería extract-msg."""
    if not _HAS_EXTRACT_MSG:
        raise BotError(
            "Librería 'extract-msg' no instalada. Ejecute: pip install extract-msg",
            "ERR-DEP",
        )
    msg = extract_msg.Message(str(path))
    adjuntos: List[Tuple[str, bytes]] = []
    for att in msg.attachments:
        nombre = att.longFilename or att.shortFilename or "adjunto_sin_nombre"
        raw_data = att.data
        # att.data puede ser bytes, bytearray, un objeto Message embebido u otro tipo
        if raw_data is None:
            data: bytes = b""
        elif isinstance(raw_data, (bytes, bytearray)):
            data = bytes(raw_data)
        else:
            data = b""
            # Mantener adjuntos embebidos (.msg/.eml) para validación de sustento.
            if hasattr(raw_data, "as_bytes") and callable(getattr(raw_data, "as_bytes")):
                try:
                    data = bytes(raw_data.as_bytes())
                except Exception:
                    data = b""
            elif hasattr(raw_data, "to_bytes") and callable(getattr(raw_data, "to_bytes")):
                try:
                    data = bytes(raw_data.to_bytes())
                except Exception:
                    data = b""
            elif hasattr(raw_data, "__bytes__"):
                try:
                    data = bytes(raw_data)
                except Exception:
                    data = b""
            if not data:
                logger.debug(
                    "Adjunto '%s' con tipo %s no pudo serializarse; se guardará vacío para trazabilidad",
                    nombre, type(raw_data).__name__,
                )
        adjuntos.append((nombre, data))
        logger.debug("Adjunto MSG: %s (%d bytes)", nombre, len(data))

    fecha_str = ""
    if msg.date:
        try:
            fecha_str = msg.date.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            fecha_str = str(msg.date)

    return EmailMeta(
        ruta_archivo = str(path),
        tipo         = "MSG",
        remitente    = str(msg.sender or ""),
        asunto       = str(msg.subject or ""),
        fecha_correo = fecha_str,
        cuerpo_texto = str(msg.body or ""),
        adjuntos     = adjuntos,
    )


def read_eml_file(path: Path) -> EmailMeta:
    """Lee un archivo .eml usando el módulo email de la stdlib."""
    raw = path.read_bytes()
    msg = _email_lib.message_from_bytes(raw, policy=_epolicy.default)

    adjuntos: List[Tuple[str, bytes]] = []
    cuerpo = ""

    for part in msg.walk():
        ct = str(part.get_content_type())
        cd = str(part.get("Content-Disposition", ""))
        fn = part.get_filename()

        if fn:
            data = part.get_payload(decode=True) or b""
            adjuntos.append((fn, data))
            logger.debug("Adjunto EML: %s (%d bytes)", fn, len(data))
        elif ct == "text/plain" and "attachment" not in cd.lower():
            payload = part.get_payload(decode=True)
            if payload:
                cuerpo = payload.decode("utf-8", errors="replace")

    return EmailMeta(
        ruta_archivo = str(path),
        tipo         = "EML",
        remitente    = str(msg.get("From", "")),
        asunto       = str(msg.get("Subject", "")),
        fecha_correo = str(msg.get("Date", "")),
        cuerpo_texto = cuerpo,
        adjuntos     = adjuntos,
    )


def read_correo(path: Path) -> EmailMeta:
    """Delega la lectura según extensión del archivo."""
    ext = path.suffix.lower()
    if ext == ".msg":
        return read_msg_file(path)
    if ext == ".eml":
        return read_eml_file(path)
    raise BotError(f"Extensión de correo no soportada: '{ext}'", "ERR-FILE")


# ═══════════════════════════════════════════════════════════════════════════════
# § 7  EXTRACCIÓN DE ACUERDOS DEL CUERPO
# ═══════════════════════════════════════════════════════════════════════════════

def _normalizar_texto_correo(texto: str) -> str:
    """Normaliza espacios especiales del correo para facilitar búsquedas."""
    texto = str(texto or "")
    texto = texto.replace("\xa0", " ")
    texto = texto.replace("\r\n", "\n").replace("\r", "\n")
    return texto


def _extraer_bloque_acuerdos(texto: str) -> Optional[str]:
    """
    Extrae el bloque de acuerdos desde la línea 'Acuerdo:' o 'Acuerdos:'.

    Regla:
    - Busca el inicio del bloque con 'Acuerdo:' o 'Acuerdos:'.
    - Ignora líneas vacías dentro del bloque.
    - Captura solo líneas que empiezan con '-'.
    - Cuando encuentra una línea no vacía que no empieza con '-', termina el bloque.
    """
    texto = _normalizar_texto_correo(texto)

    lineas_bloque: List[str] = []
    dentro_bloque = False

    for linea in texto.splitlines():
        linea_limpia = linea.strip()

        # Buscar inicio del bloque: "Acuerdo:" o "Acuerdos:"
        if not dentro_bloque:
            match_inicio = re.search(
                r"^Acuerdos?\s*:\s*(.*)$",
                linea_limpia,
                re.IGNORECASE
            )

            if match_inicio:
                dentro_bloque = True

                # Soporta casos como: "Acuerdos: - 33333"
                resto_linea = match_inicio.group(1).strip()
                if resto_linea.startswith("-"):
                    lineas_bloque.append(resto_linea)

            continue

        # Ignorar líneas vacías dentro del bloque
        if not linea_limpia:
            continue

        # Si empieza con "-", pertenece al bloque de acuerdos
        if linea_limpia.startswith("-"):
            lineas_bloque.append(linea_limpia)
            continue

        # Si ya estamos dentro y aparece una línea no vacía que no empieza con "-",
        # se termina el bloque
        break

    if not lineas_bloque:
        return None

    return "\n".join(lineas_bloque)


def extract_acuerdos(texto: str) -> List[str]:
    """
    Extrae acuerdos desde el bloque identificado en el cuerpo del correo.

    Regla esperada:
    - Buscar la sección 'Acuerdo:' o 'Acuerdos:'.
    - Capturar únicamente líneas que empiezan con '-'.
    - Extraer acuerdos según el regex configurado en Config.xml.
    """
    bloque = _extraer_bloque_acuerdos(texto)

    acuerdos_nro_caracteres = ACUERDO_CFG.get("acuerdos_nro_caracteres", "")
    if not acuerdos_nro_caracteres:
        raise BotError(
            "Config.xml: acuerdos/acuerdos_nro_caracteres no está configurado",
            "ERR-CONFIG",
        )

    if not bloque:
        logger.info("No se encontró bloque de acuerdos en el correo")
        return []

    encontrados: List[str] = []

    for acuerdo in re.findall(rf"\b\d{{{acuerdos_nro_caracteres}}}\b", bloque):
        valor = acuerdo[0] if isinstance(acuerdo, tuple) else acuerdo

        if valor not in encontrados:
            encontrados.append(valor)

    logger.info("Acuerdos extraídos del cuerpo del correo: %s", encontrados)
    return encontrados


def _build_nc_error(nombre: str, mensaje: str) -> NotaCredito:
    """Crea una NotaCredito vacía para centralizar respuestas de error XML."""
    return NotaCredito(
        nombre_archivo=nombre,
        fuente="XML",
        serie_correlativo="",
        fecha_emision=date.today(),
        moneda="",
        ruc="",
        proveedor="",
        factura_asociada="",
        fecha_factura_asociada=None,
        importe_total=Decimal("0"),
        error=mensaje,
    )


def _validar_xpaths_configurados() -> List[str]:
    """Valida que los campos requeridos por config.xml tengan XPath configurado."""
    requeridos = set(str(c).strip() for c in FALLA_CFG.get("campos_xml_requeridos", []) if str(c).strip())
    return sorted(c for c in requeridos if c not in XML_XPATHS or not XML_XPATHS.get(c))


def _extraer_campos_xml(root: Any) -> Dict[str, str]:
    """Extrae dinámicamente los campos declarados en XML_XPATHS."""
    valores: Dict[str, str] = {}
    for campo, xpaths in XML_XPATHS.items():
        valores[campo] = (_xpath_first(root, xpaths, XML_NS) or "").strip()
    return valores


def _campos_xml_faltantes(nc: NotaCredito, campos_req: List[str]) -> List[str]:
    """Valida campos requeridos contra NotaCredito sin duplicar if por campo."""
    faltantes: List[str] = []
    for campo in campos_req:
        valor = getattr(nc, campo, None)
        if campo == "importe_total":
            if not isinstance(valor, Decimal) or valor <= 0:
                faltantes.append(campo)
        elif not valor:
            faltantes.append(campo)
    return faltantes


# ═══════════════════════════════════════════════════════════════════════════════
# § 8  PARSING DE ADJUNTOS XML  (NC UBL 2.1 / SUNAT)
# ═══════════════════════════════════════════════════════════════════════════════

def _xpath_first(root: Any, xpaths: List[str], ns: Dict[str, str]) -> Optional[str]:
    """
    Evalúa una lista de XPaths y retorna el texto del primer resultado válido.
    Compatible con lxml y xml.etree.ElementTree.
    """
    for xp in xpaths:
        try:
            if _HAS_LXML:
                results = root.xpath(xp, namespaces=ns)
                if results:
                    el = results[0]
                    text = el.text if hasattr(el, "text") else str(el)
                    if text and text.strip():
                        return text.strip()
            else:
                result = root.find(xp, ns)
                if result is not None and result.text and result.text.strip():
                    return result.text.strip()
        except Exception as exc:
            logger.debug("XPath '%s' falló: %s", xp, exc)
    return None


def parse_xml_nc(nombre: str, data: bytes) -> NotaCredito:
    """
    Parsea un XML de Nota de Crédito usando los campos/XPaths definidos en config.xml.
    Evita duplicar campos en el código: XML_XPATHS define qué se extrae y
    FALLA_CFG['campos_xml_requeridos'] define qué es obligatorio.
    """
    logger.debug("Parseando XML: %s (%d bytes)", nombre, len(data))
    errores: List[str] = []

    faltantes_cfg = _validar_xpaths_configurados()
    if faltantes_cfg:
        return _build_nc_error(
            nombre,
            "config.xml inválido o incompleto en sección xml_xpaths; "
            f"faltan campos requeridos: {faltantes_cfg}",
        )

    if data.startswith(b"\xef\xbb\xbf"):
        data = data[3:]
    data = data.lstrip()

    try:
        if _HAS_LXML:
            parser = etree.XMLParser(recover=True, remove_blank_text=False)
            root = etree.fromstring(data, parser=parser)
        else:
            root = etree.fromstring(data.decode("utf-8", errors="replace"))
    except Exception as exc:
        return _build_nc_error(nombre, f"XML malformado: {exc}")

    valores = _extraer_campos_xml(root)

    fecha_str = valores.get("fecha_emision", "")
    try:
        fecha = parse_date_flexible(fecha_str) if fecha_str else date.today()
    except FechaInvalidaError as exc:
        fecha = date.today()
        errores.append(str(exc))

    imp_str = valores.get("importe_total", "0") or "0"
    try:
        importe = parse_decimal(imp_str)
    except MontoInvalidoError as exc:
        importe = Decimal("0")
        errores.append(str(exc))

    moneda = normalize_moneda(valores.get("moneda", "")) if valores.get("moneda") else ""

    fecha_factura_asociada = None
    fecha_factura_asociada_str = valores.get("fecha_factura_asociada", "")
    if fecha_factura_asociada_str:
        try:
            fecha_factura_asociada = parse_date_flexible(fecha_factura_asociada_str)
        except FechaInvalidaError as exc:
            errores.append(str(exc))

    nc = NotaCredito(
        nombre_archivo    = nombre,
        fuente            = "XML",
        serie_correlativo = valores.get("serie_correlativo", ""),
        fecha_emision     = fecha,
        moneda            = moneda,
        ruc               = valores.get("ruc", ""),
        proveedor         = valores.get("proveedor", ""),
        factura_asociada  = valores.get("factura_asociada", ""),
        fecha_factura_asociada = fecha_factura_asociada,
        importe_total     = importe,
        error             = "; ".join(errores) if errores else None,
    )

    logger.info(
        "XML NC: %-30s | %s | %s %s | Factura: %s | Error: %s",
        nc.serie_correlativo or nombre,
        nc.fecha_emision,
        nc.importe_total,
        nc.moneda,
        nc.factura_asociada or "—",
        nc.error or "OK",
    )
    return nc


# ═══════════════════════════════════════════════════════════════════════════════
# § 9  PROCESAMIENTO DE ADJUNTOS (solo XML + validaciones de soporte)
# ═══════════════════════════════════════════════════════════════════════════════

def procesar_adjuntos(
    rutas_adjuntos: Dict[str, List[Path]],
) -> Tuple[List[NotaCredito], List[str], List[str]]:
    """
    Procesa XML y valida su contraparte PDF.
    No requiere ni evalúa correo de sustento adjunto.
    """
    ncs: List[NotaCredito] = []
    errores: List[str] = []
    errores_criticos: List[str] = []

    xml_paths = rutas_adjuntos.get("xml", [])
    pdf_paths = rutas_adjuntos.get("pdf", [])

    if not xml_paths and FALLA_CFG.get("detener_si_sin_xml", True):
        errores_criticos.append("No se encontraron XML en adjuntos.")

    pdf_stems = {p.stem.upper() for p in pdf_paths}
    faltan_pdf = [x.name for x in xml_paths if x.stem.upper() not in pdf_stems]
    if faltan_pdf and FALLA_CFG.get("detener_si_falta_pdf", True):
        errores_criticos.append("Se detectaron XML sin su contraparte PDF: " + ", ".join(faltan_pdf))

    campos_req = [str(c).strip() for c in FALLA_CFG.get("campos_xml_requeridos", []) if str(c).strip()]

    for xml_path in xml_paths:
        nombre = xml_path.name
        try:
            nc = parse_xml_nc(nombre, xml_path.read_bytes())
        except Exception as exc:
            msg = f"[XML CRASH] {nombre}: {exc}"
            errores.append(msg)
            logger.exception("Excepción no controlada parseando XML '%s'", nombre)
            if FALLA_CFG.get("detener_si_xml_corrupto", True):
                errores_criticos.append(msg)
            continue

        if nc.error and FALLA_CFG.get("detener_si_xml_incompleto", True):
            msg = f"[XML ERROR] {nombre}: {nc.error}"
            errores.append(msg)
            errores_criticos.append(msg)
            continue

        faltantes_campos = _campos_xml_faltantes(nc, campos_req)
        if faltantes_campos:
            msg = f"[XML INCOMPLETO] {nombre}: faltan campos requeridos {faltantes_campos}"
            errores.append(msg)
            if FALLA_CFG.get("detener_si_xml_incompleto", True):
                errores_criticos.append(msg)
            continue

        ncs.append(nc)

    return ncs, errores, errores_criticos


# ═══════════════════════════════════════════════════════════════════════════════
# § 11  CARGA Y VALIDACIÓN DEL CIERRE
# ═══════════════════════════════════════════════════════════════════════════════

def find_cierre_file(inputs_dir: Path) -> Path:
    """Localiza el archivo de cierre más reciente en Inputs/."""
    files = sorted(inputs_dir.glob(CIERRE_GLOB))
    if not files:
        raise BotError(
            f"No se encontró archivo de cierre '{CIERRE_GLOB}' en '{inputs_dir}'",
            "ERR-FILE",
        )
    if len(files) > 1:
        logger.warning(
            "Múltiples archivos de cierre encontrados; usando el más reciente: %s",
            files[-1].name,
        )
    return files[-1]


def _map_df_columns(df: "pd.DataFrame", col_map: Dict[str, List[str]]) -> Dict[str, str]:
    """
    Retorna {campo_lógico: nombre_columna_real} aplicando normalización flexible.
    Lanza BotError (ERR-COLS) si algún campo obligatorio no se puede mapear.
    """
    norm_to_real = {normalize_col(c): c for c in df.columns}
    mapping: Dict[str, str] = {}
    faltantes: List[str] = []

    for campo, aliases in col_map.items():
        encontrado = None
        for alias in aliases:
            key = normalize_col(alias)
            if key in norm_to_real:
                encontrado = norm_to_real[key]
                break
        if encontrado:
            mapping[campo] = encontrado
            logger.debug("Columna '%s' → '%s'", campo, encontrado)
        else:
            faltantes.append(campo)

    if faltantes:
        raise BotError(
            f"Columnas faltantes en el cierre: {faltantes}. "
            f"Columnas disponibles: {list(df.columns)}",
            "ERR-COLS",
        )
    return mapping


def load_cierre(path: Path) -> List[Acuerdo]:
    """
    Carga el Excel de cierre/pre-cierre y retorna lista de Acuerdo.
    Regla aplicada: usar únicamente la hoja 'Cierre'.
    """
    if not _HAS_PANDAS:
        raise BotError("Librería 'pandas' no instalada: pip install pandas openpyxl", "ERR-DEP")

    logger.info("Cargando cierre: %s", path.name)
    try:
        xl = pd.ExcelFile(str(path))
    except Exception as exc:
        raise BotError(f"Error al abrir el cierre '{path.name}': {exc}", "ERR-FILE") from exc

    if "Cierre" not in xl.sheet_names:
        raise BotError(f"El archivo de cierre '{path.name}' no contiene la hoja obligatoria 'Cierre'", "ERR-SHEET")

    df = xl.parse("Cierre")
    logger.info("Hoja de cierre seleccionada: 'Cierre' (%d filas)", len(df))
    if df is None or df.empty:
        raise BotError(f"La hoja 'Cierre' del archivo '{path.name}' está vacía", "ERR-SHEET")

    col_map = _map_df_columns(df, CIERRE_COL_MAP)

    ruc_aliases = ["ruc", "ruc bp", "ruc/bp", "bp", "ruc proveedor", "ruc o rut del proveedor"]
    linea_desc_aliases = ["linea desc", "linea descripcion", "descripcion linea", "desc linea", "linea descripción"]
    norm_to_real = {normalize_col(c): c for c in df.columns}
    col_ruc = next((norm_to_real.get(normalize_col(a)) for a in ruc_aliases if normalize_col(a) in norm_to_real), None)
    col_linea_desc = next((norm_to_real.get(normalize_col(a)) for a in linea_desc_aliases if normalize_col(a) in norm_to_real), None)

    acuerdos: List[Acuerdo] = []
    for idx, row in df.iterrows():
        val_saldo = row[col_map["saldo"]]
        if pd.isna(val_saldo):
            continue
        try:
            saldo = parse_decimal(val_saldo)
        except MontoInvalidoError:
            logger.warning("Fila %d: saldo inválido '%s' — fila omitida", idx, val_saldo)
            continue

        ruc_val = ""
        if col_ruc:
            raw_ruc = row[col_ruc]
            ruc_val = "" if pd.isna(raw_ruc) else str(raw_ruc).strip()

        linea_desc_val = ""
        if col_linea_desc:
            raw_linea_desc = row[col_linea_desc]
            linea_desc_val = "" if pd.isna(raw_linea_desc) else str(raw_linea_desc).strip()

        acuerdos.append(Acuerdo(
            numero     = str(row[col_map["acuerdo"]]).strip(),
            proveedor  = str(row[col_map["proveedor"]]).strip(),
            moneda     = normalize_moneda(str(row[col_map["moneda"]]).strip()),
            linea      = str(row[col_map["linea"]]).strip(),
            sub_linea  = str(row[col_map["sub_linea"]]).strip(),
            saldo      = saldo,
            ruc        = ruc_val,
            linea_desc = linea_desc_val,
        ))

    logger.info("Acuerdos cargados del cierre: %d", len(acuerdos))
    return acuerdos


def filtrar_acuerdos_por_solicitud(
    todos_acuerdos: List[Acuerdo],
    acuerdos_solicitados: List[str],
) -> Tuple[List[Acuerdo], List[str]]:
    """
    Filtra el cierre usando ÚNICAMENTE los acuerdos informados en el cuerpo del correo.

    Regla clave del proceso:
    - Si el correo trae acuerdos, el cruce se realiza solo contra esos acuerdos.
    - Nunca se debe usar todo el cierre como fallback, porque eso puede procesar acuerdos que no corresponden.
    - Se preserva el orden solicitado en el correo.
    """
    solicitados: List[str] = []
    for acuerdo in acuerdos_solicitados:
        valor = str(acuerdo).strip()
        if valor and valor not in solicitados:
            solicitados.append(valor)

    por_numero: Dict[str, List[Acuerdo]] = {}
    for ac in todos_acuerdos:
        por_numero.setdefault(str(ac.numero).strip(), []).append(ac)

    filtrados: List[Acuerdo] = []
    faltantes: List[str] = []
    for numero in solicitados:
        coincidencias = por_numero.get(numero, [])
        if coincidencias:
            filtrados.extend(coincidencias)
        else:
            faltantes.append(numero)

    return filtrados, faltantes


# ═══════════════════════════════════════════════════════════════════════════════
# § 12  CARGA Y VALIDACIÓN DE TIPO DE CAMBIO
# ═══════════════════════════════════════════════════════════════════════════════

def load_tipo_cambio(path: Path) -> "pd.DataFrame":
    """
    Carga Tipo Cambio.xlsx, valida columnas obligatorias y retorna DataFrame
    normalizado con columnas internas: __fecha (date), __moneda (str), __tc (Decimal).
    """
    if not _HAS_PANDAS:
        raise BotError("Librería 'pandas' no instalada: pip install pandas openpyxl", "ERR-DEP")
    if not path.exists():
        raise BotError(f"Archivo no encontrado: '{path}'", "ERR-FILE")

    logger.info("Cargando tipo de cambio: %s", path.name)
    try:
        xl = pd.ExcelFile(str(path))
    except Exception as exc:
        raise BotError(f"Error al abrir tipo de cambio '{path.name}': {exc}", "ERR-FILE") from exc

    required_norm = {
        normalize_col(TC_COL_FECHA),
        normalize_col(TC_COL_MONEDA),
        normalize_col(TC_COL_TC_PEN),
    }

    df_tc: Optional["pd.DataFrame"] = None
    for hoja in xl.sheet_names:
        _df = xl.parse(hoja)
        cols_norm = {normalize_col(c) for c in _df.columns}
        if required_norm.issubset(cols_norm):
            df_tc = _df
            logger.info("Hoja de tipo de cambio: '%s' (%d filas)", hoja, len(_df))
            break

    if df_tc is None:
        raise BotError(
            f"No se encontró hoja con columnas obligatorias "
            f"({TC_COL_FECHA!r}, {TC_COL_MONEDA!r}, {TC_COL_TC_PEN!r}) "
            f"en '{path.name}'",
            "ERR-COLS",
        )

    # Renombrar a nombres internos
    col_rename: Dict[str, str] = {}
    for col in df_tc.columns:
        n = normalize_col(col)
        if n == normalize_col(TC_COL_FECHA):   col_rename[col] = "__fecha"
        elif n == normalize_col(TC_COL_MONEDA): col_rename[col] = "__moneda"
        elif n == normalize_col(TC_COL_TC_PEN): col_rename[col] = "__tc"

    df_tc = df_tc.rename(columns=col_rename)[["__fecha", "__moneda", "__tc"]].copy()

    # Parsear tipos
    def _parse_fecha_safe(v: Any) -> Optional[date]:
        if pd.isna(v):
            return None
        try:
            return parse_date_flexible(v)
        except FechaInvalidaError:
            return None

    def _parse_tc_safe(v: Any) -> Decimal:
        if pd.isna(v):
            return Decimal("0")
        try:
            return parse_decimal(v)
        except MontoInvalidoError:
            return Decimal("0")

    df_tc["__fecha"]  = df_tc["__fecha"].apply(_parse_fecha_safe)
    df_tc["__moneda"] = df_tc["__moneda"].apply(lambda v: normalize_moneda(str(v).strip()))
    df_tc["__tc"]     = df_tc["__tc"].apply(_parse_tc_safe)
    df_tc = df_tc.dropna(subset=["__fecha"]).copy()
    df_tc = df_tc[df_tc["__tc"] > 0].copy()

    logger.info("Tipos de cambio válidos cargados: %d registros", len(df_tc))
    return df_tc


def get_tipo_cambio(
    df_tc: "pd.DataFrame",
    moneda: str,
    fecha_ejec: date,
) -> Decimal:
    """
    Retorna el tipo de cambio PEN para `moneda` vigente al `fecha_ejec`.
    - PEN → siempre retorna Decimal('1').
    - Otras monedas → última fila con __fecha <= fecha_ejec.
    - Lanza MonedaSinTipoCambioError si no hay registro.
    """
    moneda = normalize_moneda(moneda)
    if moneda == MONEDA_BASE:
        return Decimal("1")

    sub = df_tc[
        (df_tc["__moneda"] == moneda) &
        (df_tc["__fecha"] <= fecha_ejec)
    ]

    if sub.empty:
        raise MonedaSinTipoCambioError(
            f"Sin tipo de cambio para '{moneda}' con fecha <= {fecha_ejec}. "
            f"Monedas disponibles en TC: {sorted(df_tc['__moneda'].unique().tolist())}"
        )

    tc = Decimal(str(sub.sort_values("__fecha").iloc[-1]["__tc"]))
    logger.debug("TC %s @ %s = %s", moneda, fecha_ejec, tc)
    return tc


# ═══════════════════════════════════════════════════════════════════════════════
# § 13  ASIGNACIÓN DE NCs A ACUERDOS  (FIFO secuencial)
# ═══════════════════════════════════════════════════════════════════════════════

_D0   = Decimal("0")
_PREC = Decimal("0.01")


def _to_pen(
    amount: Decimal,
    moneda: str,
    tc_fn: Callable[[str, date], Decimal],
    fecha: date,
) -> Decimal:
    """Convierte `amount` en `moneda` a PEN usando el tipo de cambio vigente."""
    tc = tc_fn(moneda, fecha)
    return (amount * tc).quantize(_PREC, rounding=ROUND_HALF_UP)


def assign_ncs_to_acuerdos(
    ncs: List[NotaCredito],
    acuerdos: List[Acuerdo],
    tc_fn: Callable[[str, date], Decimal],
    fecha_ejec: date,
) -> Tuple[List[AplicacionNC], List[Observacion]]:
    """
    Distribuye las NC contra acuerdos por proveedor/RUC, no de forma global.

    Reglas de moneda:
      - Si NC y acuerdo tienen la misma moneda, el cruce se realiza directo en esa moneda.
      - Si las monedas son distintas, ambos saldos se comparan en PEN usando TC.
      - Todo saldo final se evalúa contra la tolerancia configurada en PEN.
    """
    observaciones: List[Observacion] = []
    aplicaciones:  List[AplicacionNC] = []
    if not ncs or not acuerdos:
        return aplicaciones, observaciones

    tolerancia_pen = TOLERANCIA_PEN_SALDO_NC
    acuerdos_por_key: Dict[str, List[Acuerdo]] = {}
    for ac in acuerdos:
        key = acuerdo_match_key(ac)
        acuerdos_por_key.setdefault(key, []).append(ac)

    ac_estado: Dict[int, Dict[str, Any]] = {}
    for acs in acuerdos_por_key.values():
        for ac in acs:
            try:
                ac_tc = tc_fn(ac.moneda, fecha_ejec)
            except MonedaSinTipoCambioError as exc:
                observaciones.append(Observacion("OBS-TC", f"Acuerdo sin tipo de cambio: {ac.numero}", str(exc)))
                continue
            ac_estado[id(ac)] = {"saldo": ac.saldo.quantize(_PREC, rounding=ROUND_HALF_UP), "tc": ac_tc}

    nc_count_por_acuerdo: Dict[str, int] = {}

    for nc in ncs:
        key = nc_match_key(nc)
        acuerdos_match = acuerdos_por_key.get(key, [])
        try:
            nc_tc = tc_fn(nc.moneda, fecha_ejec)
        except MonedaSinTipoCambioError as exc:
            logger.warning("NC '%s' sin TC vigente: %s", nc.serie_correlativo, exc)
            observaciones.append(Observacion("OBS-TC", f"NC sin tipo de cambio: {nc.serie_correlativo}", str(exc)))
            continue

        nc_saldo = nc.importe_total.quantize(_PREC, rounding=ROUND_HALF_UP)
        nc_total_pen = (nc.importe_total * nc_tc).quantize(_PREC, rounding=ROUND_HALF_UP)

        if not acuerdos_match:
            saldo_pen = (nc_saldo * nc_tc).quantize(_PREC, rounding=ROUND_HALF_UP)
            if saldo_pen > tolerancia_pen:
                msg = f"NC '{nc.serie_correlativo}' no tiene acuerdos del mismo proveedor/RUC para aplicar. Saldo: {saldo_pen} PEN"
                observaciones.append(build_observacion("OBS-03", msg))
            continue

        for ac in acuerdos_match:
            estado = ac_estado.get(id(ac))
            if not estado or nc_saldo <= _D0:
                continue
            ac_saldo = estado["saldo"]
            ac_tc = estado["tc"]
            if ac_saldo <= _D0:
                continue

            nc_count_por_acuerdo[ac.numero] = nc_count_por_acuerdo.get(ac.numero, 0) + 1
            es_primera_nc = nc_count_por_acuerdo[ac.numero] == 1

            if normalize_moneda(nc.moneda) == normalize_moneda(ac.moneda):
                aplicado_moneda = min(nc_saldo, ac_saldo).quantize(_PREC, rounding=ROUND_HALF_UP)
                aplicado_pen = (aplicado_moneda * nc_tc).quantize(_PREC, rounding=ROUND_HALF_UP)
                nc_nuevo = (nc_saldo - aplicado_moneda).quantize(_PREC, rounding=ROUND_HALF_UP)
                ac_nuevo = (ac_saldo - aplicado_moneda).quantize(_PREC, rounding=ROUND_HALF_UP)
                excedente_pen = max(nc_nuevo * nc_tc, _D0).quantize(_PREC, rounding=ROUND_HALF_UP) if ac_nuevo <= _D0 else _D0
            else:
                nc_saldo_pen = (nc_saldo * nc_tc).quantize(_PREC, rounding=ROUND_HALF_UP)
                ac_saldo_pen = (ac_saldo * ac_tc).quantize(_PREC, rounding=ROUND_HALF_UP)
                aplicado_pen = min(nc_saldo_pen, ac_saldo_pen).quantize(_PREC, rounding=ROUND_HALF_UP)
                nc_nuevo = (nc_saldo - (aplicado_pen / nc_tc)).quantize(_PREC, rounding=ROUND_HALF_UP)
                ac_nuevo = (ac_saldo - (aplicado_pen / ac_tc)).quantize(_PREC, rounding=ROUND_HALF_UP)
                excedente_pen = max((nc_nuevo * nc_tc), _D0).quantize(_PREC, rounding=ROUND_HALF_UP) if ac_nuevo <= _D0 else _D0

            ac_saldo_pen_antes = (ac_saldo * ac_tc).quantize(_PREC, rounding=ROUND_HALF_UP)
            saldo_nc_pen = (nc_nuevo * nc_tc).quantize(_PREC, rounding=ROUND_HALF_UP)
            tipo_cob = "TOTAL" if ac_nuevo <= _D0 and es_primera_nc else ("MÚLTIPLE" if ac_nuevo <= _D0 else "PARCIAL")

            aplicaciones.append(AplicacionNC(
                nc_nombre              = nc.nombre_archivo,
                nc_serie               = nc.serie_correlativo,
                nc_ruc                 = nc.ruc,
                nc_proveedor           = nc.proveedor,
                nc_moneda              = nc.moneda,
                nc_fecha               = nc.fecha_emision.isoformat(),
                nc_factura_ref         = nc.factura_asociada,
                nc_factura_ref_fecha   = nc.fecha_factura_asociada.isoformat() if nc.fecha_factura_asociada else "",
                nc_importe_original    = nc.importe_total,
                nc_tipo_cambio         = nc_tc,
                nc_importe_pen         = nc_total_pen,
                acuerdo_numero         = ac.numero,
                acuerdo_proveedor      = ac.proveedor,
                acuerdo_moneda         = ac.moneda,
                acuerdo_linea          = ac.linea,
                acuerdo_linea_desc     = ac.linea_desc,
                acuerdo_sub_linea      = ac.sub_linea,
                acuerdo_saldo_pen      = ac_saldo_pen_antes,
                monto_aplicado_pen     = aplicado_pen,
                tipo_cobertura         = tipo_cob,
                saldo_pendiente_nc_pen = saldo_nc_pen,
                excedente_pen          = excedente_pen,
            ))

            nc_saldo = nc_nuevo
            estado["saldo"] = ac_nuevo

        saldo_nc_final_pen = (nc_saldo * nc_tc).quantize(_PREC, rounding=ROUND_HALF_UP)
        if saldo_nc_final_pen > tolerancia_pen:
            msg = f"NC '{nc.serie_correlativo}' tiene saldo sin aplicar: {saldo_nc_final_pen} PEN"
            observaciones.append(build_observacion("OBS-03", msg))
        elif saldo_nc_final_pen > Decimal("0.009"):
            logger.info("Saldo remanente NC dentro de tolerancia: %s PEN | NC: %s", saldo_nc_final_pen, nc.serie_correlativo)

    for acs in acuerdos_por_key.values():
        for ac in acs:
            estado = ac_estado.get(id(ac))
            if not estado:
                continue
            saldo_pen = (estado["saldo"] * estado["tc"]).quantize(_PREC, rounding=ROUND_HALF_UP)
            if saldo_pen > tolerancia_pen:
                msg = f"Acuerdo '{ac.numero}' queda con saldo pendiente: {saldo_pen} PEN"
                observaciones.append(build_observacion("OBS-04", msg))
            elif saldo_pen > Decimal("0.009"):
                logger.info("Saldo final de acuerdo dentro de tolerancia: %s PEN | Acuerdo: %s", saldo_pen, ac.numero)

    logger.info("Asignación por proveedor/RUC completada: %d aplicaciones | %d observaciones", len(aplicaciones), len(observaciones))
    return aplicaciones, observaciones


# ═══════════════════════════════════════════════════════════════════════════════
# § 14  VALIDACIÓN DE CUADRE
# ═══════════════════════════════════════════════════════════════════════════════

def validate_cuadre(
    aplicaciones: List[AplicacionNC],
    acuerdos: List[Acuerdo],
    tc_fn: Callable[[str, date], Decimal],
    fecha_ejec: date,
    tolerancia: Optional[Decimal] = None,
) -> List[Observacion]:
    """
    Compara el total aplicado en PEN contra el total de saldos del cierre.
    Genera OBS-05 si la diferencia supera la tolerancia configurada.
    """
    observaciones: List[Observacion] = []

    total_aplicado = sum(a.monto_aplicado_pen for a in aplicaciones)

    total_saldo_pen = _D0
    for ac in acuerdos:
        try:
            total_saldo_pen += _to_pen(ac.saldo, ac.moneda, tc_fn, fecha_ejec)
        except MonedaSinTipoCambioError:
            pass  # ya observado en asignación

    diferencia = abs(total_aplicado - total_saldo_pen)

    logger.info(
        "Cuadre: aplicado=%s PEN | saldo cierre=%s PEN | diferencia=%s PEN | tolerancia=±%s PEN",
        total_aplicado, total_saldo_pen, diferencia, tolerancia,
    )

    if diferencia > tolerancia:
        msg = (
            f"Diferencia: {diferencia:.2f} PEN "
            f"(aplicado={total_aplicado:.2f} | saldo={total_saldo_pen:.2f})"
        )
        logger.warning("OBS-05 – Cuadre fuera de tolerancia: %s", msg)
        observaciones.append(build_observacion("OBS-05", msg))
    return observaciones


# ═══════════════════════════════════════════════════════════════════════════════
# § 15  GENERACIÓN DE SALIDA  (JSON + Excel)
# ═══════════════════════════════════════════════════════════════════════════════

def save_json(resultado: ResultadoProceso, outputs_dir: Path) -> Path:
    """Serializa el resultado como JSON con Decimals convertidas a string."""
    outputs_dir.mkdir(parents=True, exist_ok=True)
    ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = outputs_dir / f"resultado_anticuamiento_{ts}.json"
    with open(path, "w", encoding="utf-8") as f:
        json.dump(asdict(resultado), f, default=_json_default, ensure_ascii=False, indent=2)
    logger.info("JSON guardado: %s", path.name)
    return path


def _calcular_subtotal_igv_desde_total(total: Decimal) -> Tuple[Decimal, Decimal, Decimal]:
    """
    Calcula SUB TOTAL e IGV a partir de un TOTAL que ya incluye IGV.

    Regla: TOTAL = SUB TOTAL * 1.18
    """
    total = Decimal(total).quantize(_PREC, rounding=ROUND_HALF_UP)
    subtotal = (total / Decimal("1.18")).quantize(_PREC, rounding=ROUND_HALF_UP)
    igv = (total - subtotal).quantize(_PREC, rounding=ROUND_HALF_UP)
    return subtotal, igv, total


def _tipo_documento_ingresar_datos(moneda: str) -> str:
    """Retorna el tipo de documento para la hoja de carga ingresar_datos."""
    return (
        "NOTA DE CRÉDITO-NACIONAL"
        if normalize_moneda(moneda) == MONEDA_BASE
        else "NOTA DE CRÉDITO-DEL EXTERIOR"
    )


def _build_ingresar_datos_rows(aplicaciones: List[AplicacionNC]) -> List[Dict[str, Any]]:
    """
    Construye la hoja con el formato de ingresar_datos_plantilla.xlsx.

    Como el proceso trabaja el cruce en PEN, el TOTAL usado para la hoja es el
    monto aplicado en PEN por cada acuerdo. A partir de ese TOTAL se calcula
    SUB TOTAL e IGV con la regla del 18%.
    """
    rows: List[Dict[str, Any]] = []

    for app in aplicaciones:
        subtotal, igv, total = _calcular_subtotal_igv_desde_total(app.monto_aplicado_pen)
        rows.append({
            "TIPO DE DOCUMENTO": _tipo_documento_ingresar_datos(app.nc_moneda),
            "RUC O RUT DEL PROVEEDOR": app.nc_ruc,
            "RAZON SOCIAL": app.nc_proveedor,
            "FECHA DE EMISION ": app.nc_fecha,
            "SERIE Y CORRELATIVO": app.nc_serie,
            "N° ACUERDO": app.acuerdo_numero,
            "SUB TOTAL": float(subtotal),
            "IGV ": float(igv),
            "TOTAL": float(total),
            "MONEDA": MONEDA_BASE,
            "FACTURA ASOCIADA": app.nc_factura_ref,
            "FECHA DE EMISION DE FACTURA ASOCIADA": app.nc_factura_ref_fecha,
            "LINEA": format_linea_final(app.acuerdo_linea, app.acuerdo_linea_desc),
            "ARCHIVO_NC_RUTA_LOCAL": str(TEMP_DIR / app.nc_nombre),
        })

    return rows



def save_ingresar_datos_csv(
    aplicaciones: List[AplicacionNC],
    outputs_dir: Path,
    timestamp: Optional[str] = None,
) -> Path:
    """
    Genera un archivo CSV con el mismo contenido de la hoja 'Resultado'.
    El delimitador requerido para el archivo es palote: |
    """
    if not _HAS_PANDAS:
        raise BotError("pandas no instalado: pip install pandas openpyxl", "ERR-DEP")

    outputs_dir.mkdir(parents=True, exist_ok=True)
    ts = timestamp or datetime.now().strftime("%Y%m%d_%H%M%S")
    path = outputs_dir / f"resultado_plantilla_nc.csv"

    ingresar_datos_columns = [
        "TIPO DE DOCUMENTO",
        "RUC O RUT DEL PROVEEDOR",
        "RAZON SOCIAL",
        "FECHA DE EMISION ",
        "SERIE Y CORRELATIVO",
        "N° ACUERDO",
        "SUB TOTAL",
        "IGV ",
        "TOTAL",
        "MONEDA",
        "FACTURA ASOCIADA",
        "FECHA DE EMISION DE FACTURA ASOCIADA",
        "LINEA",
        "ARCHIVO_NC_RUTA_LOCAL",
    ]
    ingresar_datos_rows = _build_ingresar_datos_rows(aplicaciones)
    df_ingresar_datos = pd.DataFrame(ingresar_datos_rows, columns=ingresar_datos_columns)
    df_ingresar_datos.to_csv(path, sep="|", index=False, encoding="utf-8-sig")

    logger.info("CSV Resultado guardado: %s", path.name)
    return path

def _format_fecha_ejecucion_excel(value: Any) -> str:
    """Retorna la fecha de ejecución en formato yyyy-mm-dd hh:mm:ss."""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")

    s = str(value or "").strip()
    if not s:
        return ""

    try:
        return datetime.fromisoformat(s).strftime("%Y-%m-%d %H:%M:%S")
    except ValueError:
        return s[:19].replace("T", " ")


def _to_excel_number(value: Any) -> float:
    """Convierte valores Decimal/string numérico a float para aplicar formato Excel."""
    return float(parse_decimal(value).quantize(_PREC, rounding=ROUND_HALF_UP))


def save_excel(
    resultado: ResultadoProceso,
    aplicaciones: List[AplicacionNC],
    acuerdos_activos: List[Acuerdo],
    observaciones: List[Observacion],
    outputs_dir: Path,
) -> Path:
    """
    Genera un Excel con 5 hojas:
      - Info General : resumen del proceso
      - Aplicaciones NC : detalle de cada cruce NC ↔ Acuerdo
      - Resumen Acuerdos : saldo inicial, aplicado y final por acuerdo
      - Observaciones : lista de todos los códigos y mensajes
      - Resultado : formato de carga para la plantilla NC
    """
    if not _HAS_PANDAS:
        raise BotError("pandas no instalado: pip install pandas openpyxl", "ERR-DEP")

    outputs_dir.mkdir(parents=True, exist_ok=True)
    ts   = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = outputs_dir / f"resultado_anticuamiento_{ts}.xlsx"

    with pd.ExcelWriter(str(path), engine="openpyxl") as writer:

        # ── Hoja 1: Info General ─────────────────────────────────────────
        info_rows = [
            ("Estado",                   resultado.estado),
            ("Fecha Ejecución",          _format_fecha_ejecucion_excel(resultado.fecha_ejecucion)),
            ("Correo Origen",            resultado.correo_origen),
            ("Acuerdos Identificados",   ", ".join(resultado.acuerdos_identificados) or "—"),
            ("NCs Procesadas",           len(resultado.ncs_procesadas)),
            ("Aplicaciones Generadas",   len(resultado.aplicaciones)),
            ("Total Aplicado (PEN)",     _to_excel_number(resultado.resumen.get("total_aplicado_pen", "0"))),
            ("Total NC (PEN)",           _to_excel_number(resultado.resumen.get("total_nc_pen", "0"))),
            ("Saldo Pendiente NC (PEN)", _to_excel_number(resultado.resumen.get("total_pendiente_nc_pen", "0"))),
            ("Observaciones",            len(resultado.observaciones)),
        ]
        pd.DataFrame(info_rows, columns=["Campo", "Valor"]).to_excel(
            writer, sheet_name="Info General", index=False
        )

        ws_info = writer.book["Info General"]
        ws_info.column_dimensions["A"].width = 28
        ws_info.column_dimensions["B"].width = 28

        # ── Hoja 2: Aplicaciones NC ──────────────────────────────────────
        if aplicaciones:
            rows = []
            for a in aplicaciones:
                rows.append({
                    "NC – Archivo":            a.nc_nombre,
                    "NC – Serie/Correlativo":  a.nc_serie,
                    "NC – RUC":                a.nc_ruc,
                    "NC – Proveedor":          a.nc_proveedor,
                    "NC – Moneda":             a.nc_moneda,
                    "NC – Fecha Emisión":      a.nc_fecha,
                    "NC – Factura Ref.":       a.nc_factura_ref,
                    "NC – Importe Original":   float(a.nc_importe_original),
                    "NC – Tipo Cambio":        float(a.nc_tipo_cambio),
                    "NC – Importe PEN":        float(a.nc_importe_pen),
                    "Acuerdo – Número":        a.acuerdo_numero,
                    "Acuerdo – Proveedor":     a.acuerdo_proveedor,
                    "Acuerdo – Moneda":        a.acuerdo_moneda,
                    "Acuerdo – Línea":         format_linea_final(a.acuerdo_linea, a.acuerdo_linea_desc),
                    "Acuerdo – Línea Código":  a.acuerdo_linea,
                    "Acuerdo – Línea Desc":    a.acuerdo_linea_desc,
                    "Acuerdo – Sub Línea":     a.acuerdo_sub_linea,
                    "Acuerdo – Saldo (PEN)":   float(a.acuerdo_saldo_pen),
                    "Monto Aplicado (PEN)":    float(a.monto_aplicado_pen),
                    "Tipo Cobertura":          a.tipo_cobertura,
                    "Saldo Pend. NC (PEN)":    float(a.saldo_pendiente_nc_pen),
                    "Excedente NC (PEN)":      float(a.excedente_pen),
                })
            pd.DataFrame(rows).to_excel(writer, sheet_name="Aplicaciones NC", index=False)
        else:
            pd.DataFrame(columns=["Sin aplicaciones generadas"]).to_excel(
                writer, sheet_name="Aplicaciones NC", index=False
            )

        # ── Hoja 3: Resumen Acuerdos ─────────────────────────────────────
        ac_resumen: Dict[str, Dict] = {}
        for app in aplicaciones:
            n = app.acuerdo_numero
            if n not in ac_resumen:
                ac_resumen[n] = {
                    "Acuerdo":            n,
                    "Proveedor":          app.acuerdo_proveedor,
                    "Moneda":             app.acuerdo_moneda,
                    "Línea":              format_linea_final(app.acuerdo_linea, app.acuerdo_linea_desc),
                    "Línea Código":       app.acuerdo_linea,
                    "Línea Desc":         app.acuerdo_linea_desc,
                    "Sub Línea":          app.acuerdo_sub_linea,
                    "Saldo Inicial PEN":  float(app.acuerdo_saldo_pen),
                    "Total Aplicado PEN": 0.0,
                    "Saldo Final PEN":    float(app.acuerdo_saldo_pen),
                    "Tipo Cobertura":     app.tipo_cobertura,
                    "Estado":             "PENDIENTE",
                }
            ac_resumen[n]["Total Aplicado PEN"] = round(
                ac_resumen[n]["Total Aplicado PEN"] + float(app.monto_aplicado_pen), 2
            )
            ac_resumen[n]["Saldo Final PEN"] = round(
                ac_resumen[n]["Saldo Inicial PEN"] - ac_resumen[n]["Total Aplicado PEN"], 2
            )
            ac_resumen[n]["Tipo Cobertura"] = app.tipo_cobertura
            ac_resumen[n]["Estado"] = (
                "CUBIERTO" if ac_resumen[n]["Saldo Final PEN"] <= 0.01 else "PARCIAL"
            )

        if ac_resumen:
            pd.DataFrame(list(ac_resumen.values())).to_excel(
                writer, sheet_name="Resumen Acuerdos", index=False
            )

        # ── Hoja 4: Observaciones ────────────────────────────────────────
        obs_rows = [
            {"Código": o.codigo, "Descripción": o.descripcion, "Detalle": o.detalle}
            for o in observaciones
        ] if observaciones else [{"Código": "—", "Descripción": "Sin observaciones", "Detalle": ""}]
        pd.DataFrame(obs_rows).to_excel(writer, sheet_name="Observaciones", index=False)

        # ── Hoja 5: Resultado ────────────────────────────────────────────
        resultado_columns = [
            "TIPO DE DOCUMENTO",
            "RUC O RUT DEL PROVEEDOR",
            "RAZON SOCIAL",
            "FECHA DE EMISION ",
            "SERIE Y CORRELATIVO",
            "N° ACUERDO",
            "SUB TOTAL",
            "IGV ",
            "TOTAL",
            "MONEDA",
            "FACTURA ASOCIADA",
            "FECHA DE EMISION DE FACTURA ASOCIADA",
            "LINEA",
            "ARCHIVO_NC_RUTA_LOCAL",
        ]
        resultado_rows = _build_ingresar_datos_rows(aplicaciones)
        pd.DataFrame(resultado_rows, columns=resultado_columns).to_excel(
            writer, sheet_name="Resultado", index=False
        )

        # ws_resultado = writer.book["Resultado"]
        # for col_letter in ("G", "H", "I"):
        #     for cell in ws_resultado[col_letter][1:]:
        #         cell.number_format = '#,##0.00'
        # ws_resultado.column_dimensions["N"].width = 95

    logger.info("Excel guardado: %s", path.name)
    return path


# ═══════════════════════════════════════════════════════════════════════════════
# § 16  ORQUESTADOR PRINCIPAL
# ═══════════════════════════════════════════════════════════════════════════════

def _emit_error_result(
    correo_origen: str,
    observaciones: List[Observacion],
    detalle_tecnico: Dict[str, Any],
) -> None:
    """Persiste un resultado OBSERVADO cuando el proceso falla tempranamente."""
    resultado = ResultadoProceso(
        estado                 = "OBSERVADO",
        fecha_ejecucion        = datetime.now().isoformat(),
        correo_origen          = correo_origen,
        acuerdos_identificados = [],
        ncs_procesadas         = [],
        aplicaciones           = [],
        observaciones          = [_safe_asdict(o) for o in observaciones],
        resumen                = {},
        detalle_tecnico        = detalle_tecnico,
    )
    try:
        save_json(resultado, OUTPUTS_DIR)
    except Exception as exc:
        logger.error("No se pudo guardar resultado de error: %s", exc)


def main() -> None:
    try:
        config_path = resolve_config_path()
        load_runtime_config(config_path)

        limpiar_contenido_directorio(OUTPUTS_DIR)
        limpiar_contenido_directorio(TEMP_DIR)

        setup_logging()
    except BotError as exc:
        print(f"ERROR CRÍTICO de configuración: [{exc.codigo}] {exc}")
        sys.exit(1)

    separador = "=" * 70
    logger.info(separador)
    logger.info("  Bot Anticuamiento NC – Generación de Solicitud  v1.0.0")
    logger.info("  Fecha ejecución: %s", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    logger.info(separador)

    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)

    todas_obs:       List[Observacion]   = []
    detalle_tecnico: Dict[str, Any]      = {"pasos": [], "errores": []}
    fecha_ejec = date.today()
    correo_origen = "—"

    # ── PASO 1: Validar existencia y lectura del correo ───────────────────────
    logger.info("[1/8] Buscando y leyendo correo en Inputs/")
    try:
        correo_path = find_correo_file(INPUTS_DIR)
        email_meta  = read_correo(correo_path)
        correo_origen = email_meta.ruta_archivo
        detalle_tecnico["pasos"].append(
            f"Correo leído: {correo_path.name} | Tipo: {email_meta.tipo} "
            f"| Adjuntos: {len(email_meta.adjuntos)}"
        )
        logger.info(
            "Correo: '%s' | De: %s | Asunto: '%s'",
            correo_path.name, email_meta.remitente, email_meta.asunto,
        )
    except BotError as exc:
        logger.error("ERROR CRÍTICO al leer correo: [%s] %s", exc.codigo, exc)
        todas_obs.append(Observacion(exc.codigo, str(exc)))
        detalle_tecnico["errores"].append(str(exc))
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    # ── PASO 2: Validar acuerdos en el cuerpo del correo ──────────────────────
    logger.info("[2/8] Extrayendo números de acuerdo del cuerpo del correo")
    try:
        acuerdos_ids = extract_acuerdos(email_meta.cuerpo_texto)
    except BotError as exc:
        logger.error("ERROR al extraer acuerdos: [%s] %s", exc.codigo, exc)
        todas_obs.append(Observacion(exc.codigo, str(exc)))
        detalle_tecnico["errores"].append(str(exc))
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    detalle_tecnico["pasos"].append(f"Acuerdos identificados: {acuerdos_ids or 'ninguno'}")
    if not acuerdos_ids:
        todas_obs.append(build_observacion(
            "OBS-02",
            f"Asunto: {email_meta.asunto} | Longitud cuerpo: {len(email_meta.cuerpo_texto)} chars",
        ))
        logger.warning("OBS-02 – Sin acuerdos identificados en el correo")
        # if ACUERDO_CFG.get("detener_si_sin_acuerdos", True):
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
            # return

    # ── PASO 3: Exportar adjuntos XML/PDF ─────────────────────────────────────
    logger.info("[3/8] Exportando adjuntos a Temp")
    try:
        rutas_adjuntos = exportar_adjuntos_a_temp(email_meta.adjuntos)
        detalle_tecnico["pasos"].append(
            "Adjuntos exportados a Temp raíz: "
            f"XML={len(rutas_adjuntos.get('xml', []))}, "
            f"PDF={len(rutas_adjuntos.get('pdf', []))}, "
            f"Ignorados={len(rutas_adjuntos.get('ignorados', []))}"
        )
    except Exception as exc:
        logger.exception("ERROR exportando adjuntos a Temp: %s", exc)
        todas_obs.append(Observacion("ERR-TEMP", f"No se pudo exportar adjuntos a Temp: {exc}"))
        detalle_tecnico["errores"].append(str(exc))
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    # ── PASO 4: Validar XML + PDF contraparte y procesar XML ──────────────────
    logger.info("[4/8] Procesando XMLs y validando reglas de soporte")
    ncs, adj_errores, adj_criticos = procesar_adjuntos(rutas_adjuntos)

    if adj_criticos:
        for msg in adj_criticos:
            logger.error("FALLA CRÍTICA – %s", msg)
            todas_obs.append(build_observacion("OBS-CRIT", msg))
            detalle_tecnico["errores"].append(msg)
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    for err in adj_errores:
        detalle_tecnico["errores"].append(err)
    detalle_tecnico["pasos"].append(f"NCs procesadas: {len(ncs)} | Errores adjuntos: {len(adj_errores)}")

    if not ncs:
        todas_obs.append(build_observacion(
            "OBS-01",
            "; ".join(adj_errores) if adj_errores else "No se encontraron XML procesables en el correo.",
        ))
        logger.warning("OBS-01 – Sin NCs procesables")
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    # ── PASO 5: Validar existencia/carga de Cierre y cruzar solo acuerdos del correo ─
    logger.info("[5/8] Cargando archivo de Cierre")
    try:
        cierre_path   = find_cierre_file(INPUTS_DIR)
        todos_acuerdos = load_cierre(cierre_path)
        detalle_tecnico["pasos"].append(
            f"Cierre cargado: {cierre_path.name} | Acuerdos: {len(todos_acuerdos)}"
        )
    except BotError as exc:
        logger.error("ERROR al cargar cierre: [%s] %s", exc.codigo, exc)
        todas_obs.append(Observacion(exc.codigo, str(exc)))
        detalle_tecnico["errores"].append(str(exc))
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    acuerdos_activos, acuerdos_faltantes = filtrar_acuerdos_por_solicitud(todos_acuerdos, acuerdos_ids)
    if acuerdos_faltantes:
        detalle = "Acuerdos solicitados no encontrados en el cierre: " + ", ".join(acuerdos_faltantes)
        logger.warning("OBS-06 – %s", detalle)
        todas_obs.append(build_observacion("OBS-06", detalle))
        detalle_tecnico["errores"].append(detalle)

    if not acuerdos_activos:
        detalle = "No hay acuerdos válidos para procesar después del cruce correo vs cierre."
        if not acuerdos_faltantes:
            detalle_tecnico["errores"].append(detalle)
            todas_obs.append(build_observacion("OBS-06", detalle))
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    # if acuerdos_faltantes and ACUERDO_CFG.get("detener_si_acuerdos_no_en_cierre", True):
    if acuerdos_faltantes:
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    detalle_tecnico["pasos"].append(
        f"Acuerdos activos para asignación: {len(acuerdos_activos)} de {len(todos_acuerdos)} "
        f"| Solicitados en correo: {len(acuerdos_ids)}"
    )

    # ── PASO 6: Validar existencia/carga de Tipo de Cambio ────────────────────
    logger.info("[6/8] Cargando Tipo de Cambio")
    try:
        if TIPO_CAMBIO_PATH.exists():
            df_tc = load_tipo_cambio(TIPO_CAMBIO_PATH)
            detalle_tecnico["pasos"].append(f"Tipo de cambio cargado: {len(df_tc)} registros")
        else:
            monedas_requeridas = sorted({
                normalize_moneda(x.moneda)
                for x in list(ncs) + list(acuerdos_activos)
                if normalize_moneda(x.moneda) != MONEDA_BASE
            })
            if monedas_requeridas:
                raise BotError(
                    f"Archivo de tipo de cambio no encontrado: '{TIPO_CAMBIO_PATH}'. Monedas no base requeridas: {monedas_requeridas}",
                    "ERR-FILE",
                )
            df_tc = pd.DataFrame(columns=["__fecha", "__moneda", "__tc"])
            detalle_tecnico["pasos"].append("Tipo de cambio no requerido: todos los importes activos están en moneda base")
    except BotError as exc:
        logger.error("ERROR al cargar tipo de cambio: [%s] %s", exc.codigo, exc)
        todas_obs.append(Observacion(exc.codigo, str(exc)))
        detalle_tecnico["errores"].append(str(exc))
        _emit_error_result(correo_origen, todas_obs, detalle_tecnico)
        return

    def tc_fn(moneda: str, fecha: date) -> Decimal:
        return get_tipo_cambio(df_tc, moneda, fecha)

    # ── PASO 7: Asignación de NCs a acuerdos filtrados ────────────────────────
    logger.info("[7/8] Asignando NCs a acuerdos filtrados por correo")
    aplicaciones: List[AplicacionNC] = []
    try:
        aplicaciones, obs_asig = assign_ncs_to_acuerdos(
            ncs, acuerdos_activos, tc_fn, fecha_ejec
        )
        todas_obs.extend(obs_asig)
    except Exception as exc:
        logger.exception("Error inesperado en asignación: %s", exc)
        todas_obs.append(Observacion("ERR-ASIG", f"Error en asignación: {exc}"))
        detalle_tecnico["errores"].append(f"Error asignación: {exc}")

    detalle_tecnico["pasos"].append(f"Aplicaciones generadas: {len(aplicaciones)}")

    # Validar cuadre contra los acuerdos realmente solicitados/procesables.
    if aplicaciones and acuerdos_activos:
        obs_cuadre = validate_cuadre(
            aplicaciones, acuerdos_activos, tc_fn, fecha_ejec, TOLERANCIA_PEN_SALDO_NC
        )
        todas_obs.extend(obs_cuadre)

    # ── PASO 8: Generar resultado y guardar ───────────────────────────────────
    logger.info("[8/8] Generando resultado")

    total_nc_pen = _D0
    for nc in ncs:
        try:
            total_nc_pen += _to_pen(nc.importe_total, nc.moneda, tc_fn, fecha_ejec)
        except MonedaSinTipoCambioError:
            pass

    total_aplicado_pen     = sum(a.monto_aplicado_pen for a in aplicaciones)
    total_pendiente_nc_pen = max(total_nc_pen - total_aplicado_pen, _D0)

    resumen: Dict[str, Any] = {
        "total_ncs":              len(ncs),
        "total_acuerdos":         len(acuerdos_activos),
        "total_acuerdos_cierre":  len(todos_acuerdos),
        "total_acuerdos_correo":  len(acuerdos_ids),
        "acuerdos_no_en_cierre":  acuerdos_faltantes,
        "total_aplicaciones":     len(aplicaciones),
        "total_nc_pen":           str(total_nc_pen),
        "total_aplicado_pen":     str(total_aplicado_pen),
        "total_pendiente_nc_pen": str(total_pendiente_nc_pen),
        "observaciones_count":    len(todas_obs),
    }

    codigos_obs = {o.codigo for o in todas_obs}
    estado = "OBSERVADO" if codigos_obs else "CONCLUIDO"
    logger.info("Estado final: %s | Observaciones: %s", estado, sorted(codigos_obs))

    resultado = ResultadoProceso(
        estado                 = estado,
        fecha_ejecucion        = datetime.now().isoformat(),
        correo_origen          = correo_origen,
        acuerdos_identificados = acuerdos_ids,
        ncs_procesadas         = [_safe_asdict(nc) for nc in ncs],
        aplicaciones           = [_safe_asdict(a)  for a  in aplicaciones],
        observaciones          = [_safe_asdict(o)  for o  in todas_obs],
        resumen                = resumen,
        detalle_tecnico        = detalle_tecnico,
    )

    try:
        json_path  = save_json(resultado, OUTPUTS_DIR)
        excel_path = save_excel(resultado, aplicaciones, acuerdos_activos, todas_obs, OUTPUTS_DIR)
        csv_path   = save_ingresar_datos_csv(aplicaciones, OUTPUTS_DIR)
        logger.info(
            "Archivos generados: %s | %s | %s",
            json_path.name,
            excel_path.name,
            csv_path.name,
        )
    except Exception as exc:
        logger.exception("Error al guardar salidas: %s", exc)
        return

    logger.info(separador)
    logger.info("  Proceso finalizado: %s", estado)
    logger.info(separador)


# ═══════════════════════════════════════════════════════════════════════════════
# PUNTO DE ENTRADA
# ═══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    main()
