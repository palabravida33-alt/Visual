# -*- coding: utf-8 -*-
r"""
OFICIO SP OF-FIN-26-1100 - BANCO SANTANDER CHILE
================================================
Arma lo que se puede automatizar de la respuesta al oficio, a partir de:
  - el D-2.16 CONSOLIDADO (D-2.16_consolidado.xlsx: fecha_informe, fondo, archivo_xml, numero_hoja, numero_linea,
    tipo_instrumento, serie, ejercicio_contrato, fecha_suscripcion, unidades, ..., valorizacion_superintendencia,
    valorizacion_administradora, valorizacion_contraparte, tasa_pactada_fondo, tasa_pactada_contraparte), o los
    D-2.16 originales de cada dia (sirven igual);
  - los reportes diarios de Santander, una carpeta por dia (D2.16\Oficio\MTM\Santander\AAAA-MM-DD):
    REPORTE MTM FORWARD / SWAP AFP CUPRUM AAAA-MM-DD.xlsx.
Reconoce cada archivo por su contenido (no por el nombre).

Que hace (solo lee las dos rutas que le das; no modifica ni borra nada de lo existente):
  - valorizacion_contraparte (letra d del oficio), con la misma logica del Informe Diario:
       - para cada fecha_informe usa los reportes de Santander de la carpeta de ESE dia (los que llegaron ese dia);
       - cada fila de Santander (serie STD...) se parea con su operacion del banco por fondo, tipo, moneda, nominal
         (unidades), vencimiento, precio / tasa y fecha de suscripcion (Santander no informa el tranDeal);
       - valorizacion_contraparte = MTM NETO CLP del banco x -1 (el banco informa desde su lado) / 1000 (el
         reporte viene en pesos y el D-2.16 en miles de pesos). No usa ningun tipo de cambio.
  - Deja el resultado en una carpeta nueva JUNTO AL CONSOLIDADO: "Resultado valorizacion contraparte AAAAMMDD_HHMMSS":
       - copia del consolidado con valorizacion_contraparte llenada solo donde estaba vacia o en 0 (lo que ya tenia
         otro valor no se pisa) y 3 columnas a la derecha para el levantamiento (MTM Santander x -1 en miles,
         N de operacion de Santander y resultado del pareo);
       - un resumen por dia y fondo con lo que no calzo de cada lado y "Control del proceso.xlsx".
  Opcional, solo si se pide (no corren por defecto): --anexo3 (letra c: valorizaciones diarias de octubre y umbral),
  --conciliacion (letra a) y --correos (letra b: copia correos de Outlook).
El signo (x -1) y la unidad (/1000) se controlan contra valorizacion_superintendencia y quedan en el control.

Uso:  doble clic en OFICIO_SANTANDER.bat. Pregunta:
        1) la carpeta de Santander (con una carpeta por fecha: ...\D2.16\Oficio\MTM\Santander\AAAA-MM-DD);
        2) el archivo del D-2.16 consolidado (tu copia local);
      (Enter = la de la vez anterior; quedan en oficio_santander_rutas.json junto a la script). Despues muestra que
      fechas encontro y pregunta cuales procesar (Enter = todas, o una fecha / un rango para probar). Despues de una
      prueba ofrece seguir con todas. Mientras corre, el PC no se suspende.
      python oficio_santander.py --santander "C:\...\MTM\Santander" --consolidado "C:\...\D-2.16_consolidado.xlsx"
      python oficio_santander.py --todas              todas las fechas sin preguntar nada (para dejarla corriendo)
      python oficio_santander.py --reemplazar         pisa tambien valorizacion_contraparte que ya tenia otro valor
      python oficio_santander.py --buscar-en "C:\...\Oficio 23796\Santander" --buscar-en "C:\...\D2.16\Oficio"
      python oficio_santander.py --desde 01-08-2026 --hasta 11-12-2026 --mes-anexo3 2026-10
      python oficio_santander.py --anexo3 --conciliacion --correos   ademas las letras c, a y b (no corren por defecto)
      python oficio_santander.py --revisar-todo       vuelve a abrir todos los archivos (sin usar lo recordado)
      python oficio_santander.py --todas-las-carpetas busca en las 4 carpetas del oficio (por defecto solo en la
                                                      de testeo: D2.16\Oficio\MTM\Santander)
La primera vez revisa cada Excel de las carpetas (si estan solo en OneDrive en la nube, Windows los descarga y tarda);
lo que ya reviso lo recuerda en oficio_santander_catalogo.json (junto a la script), asi la siguiente vez es rapido.
Python 3.7 o mas nuevo con openpyxl (Anaconda lo trae). Para los correos: Outlook abierto y pywin32.
"""
import argparse
import collections
import datetime as dt
import json
import math
import os
import re
import shutil
import sys
import threading
import time
import traceback
import unicodedata
from pathlib import Path

VERSION = "2.1.0"

# ----------------------------------------------------------------------------------------------- configuracion
CASA = Path.home()
CYC = CASA / "Principal Financial Group" / "Gerencia Finanzas AFP - Control y Cumplimiento Inversiones"
OFICIO_D216 = CYC / "D2.16" / "Oficio"
OFICIO_BO = CYC / "BackOffice" / "01 Cartas SP" / "Oficio 23796"
# Donde busca los archivos: por ahora SOLO la carpeta de testeo. Las del oficio completo se usan con
# --todas-las-carpetas (o pegando otra carpeta cuando la script lo pregunta, o con --buscar-en).
BUSCAR_EN = [OFICIO_D216 / "MTM" / "Santander"]
BUSCAR_EN_OFICIO = [OFICIO_BO / "Santander", OFICIO_D216 / "MTM" / "Santander", OFICIO_D216 / "Informes_Originales",
                    OFICIO_BO / "D 2.16 octubre ID enviados"]
NUMERO_OFICIO = "OF-FIN-26-1100"
PREFIJO_SERIE = "STD"               # filas de Santander en el D-2.16
CONTRAPARTE_VMETRIX = "STD"          # counterparty de Vmetrix que empieza asi (STD_CUP)
DOMINIOS_CORREO = ("santander.cl",)
UMBRAL_USD = 500000.0
DESDE = dt.date(2026, 8, 1)
MES_ANEXO3 = (2026, 10)
OPERACION_CONSULTADA = (dt.date(2026, 10, 22), "C")
# Contratos con garantia (los del umbral): los suscritos desde esta fecha. None = se deduce del D-2.16: primer contrato
# de Santander cuyo INS_INSTRUMENTO parte con "Y" (en noviembre: YNMC / YNMV desde el 06-10-2026). Es un supuesto:
# revisalo con el contrato de garantias (CSA) y cambialo con --desde-garantias si no es asi.
DESDE_GARANTIAS = None
FAMILIA_GARANTIAS = "Y"
FERIADOS_CL = {dt.date(2026, m, d) for m, d in ((1, 1), (4, 3), (4, 4), (5, 1), (5, 21), (6, 21), (6, 29), (7, 16),
                                                (8, 15), (9, 18), (9, 19), (10, 12), (10, 31), (11, 1), (12, 8),
                                                (12, 25))}
MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7, "agosto": 8,
         "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}
CARPETAS_PROPIAS = ("resultado_oficio_", "resultado valorizacion contraparte")
# Santander informa el MTM desde su lado y en pesos: lado del fondo = x -1; el D-2.16 va en miles de pesos = / 1000
SIGNO_SANTANDER = -1
FACTOR_SANTANDER = 0.001
MAX_ARCHIVOS = 5000
# Memoria de la primera pasada: que es cada archivo y de que fecha (por ruta, tamano y fecha de modificacion). Si el
# archivo cambia, se vuelve a revisar. Solo tiene rutas, tipos y fechas. Se ignora con --revisar-todo.
MEMORIA_CATALOGO = Path(__file__).resolve().parent / "oficio_santander_catalogo.json"
FORMATO_MEMORIA = 4
EN_LA_NUBE = 0x400000 | 0x40000 | 0x1000     # atributos de Windows de un archivo de OneDrive que no esta descargado
AVISAR_CADA = 30                             # segundos: aviso si un archivo se demora en abrir

LOG = []


def decir(texto=""):
    print(texto)
    sys.stdout.flush()
    LOG.append(texto)


def durar(seg):
    seg = int(max(0, seg))
    if seg < 60:
        return "%d s" % seg
    if seg < 3600:
        return "%d min %02d s" % (seg // 60, seg % 60)
    return "%d h %02d min" % (seg // 3600, (seg % 3600) // 60)


def en_la_nube(p):
    """True si OneDrive tiene el archivo solo en la nube (Windows lo descarga al abrirlo)."""
    try:
        return bool(getattr(os.stat(str(p)), "st_file_attributes", 0) & EN_LA_NUBE)
    except OSError:
        return False


class Latido(object):
    """Mientras se lee un archivo, cada AVISAR_CADA segundos avisa si sigue en el mismo (suele ser OneDrive
    descargandolo), para que se vea que la script no esta pegada."""

    def __init__(self, cada=AVISAR_CADA):
        self.cada = cada
        self.ruta = None
        self.t0 = None
        self._fin = threading.Event()
        self._hilo = threading.Thread(target=self._correr)
        self._hilo.daemon = True

    def __enter__(self):
        self._hilo.start()
        return self

    def __exit__(self, *exc):
        self._fin.set()
        return False

    def leyendo(self, ruta):
        self.ruta, self.t0 = ruta, time.time()

    def _correr(self):
        while not self._fin.wait(self.cada):
            ruta, t0 = self.ruta, self.t0
            if ruta is not None and t0 is not None and time.time() - t0 >= self.cada:
                decir("      ... sigue abriendo %s (%s; si esta en la nube, OneDrive lo esta descargando)" %
                      (Path(ruta).name, durar(time.time() - t0)))


def leer_memoria():
    try:
        datos = json.loads(MEMORIA_CATALOGO.read_text(encoding="utf-8"))
        if datos.get("formato") == FORMATO_MEMORIA and isinstance(datos.get("archivos"), dict):
            return datos["archivos"]
    except Exception:
        pass
    return {}


def guardar_memoria(archivos):
    try:
        tmp = MEMORIA_CATALOGO.with_name(MEMORIA_CATALOGO.name + ".tmp")
        tmp.write_text(json.dumps({"formato": FORMATO_MEMORIA, "archivos": archivos}, ensure_ascii=True, indent=0),
                       encoding="utf-8")
        os.replace(str(tmp), str(MEMORIA_CATALOGO))
    except Exception:
        pass


# ----------------------------------------------------------------------------------------------- utilidades
def clave(v):
    """Texto -> clave para comparar encabezados: sin tildes, minusculas, solo letras y numeros."""
    t = unicodedata.normalize("NFKD", str(v or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]", "", t.lower())


def ascii_txt(v):
    return unicodedata.normalize("NFKD", str(v or "")).encode("ascii", "ignore").decode("ascii")


def num(v):
    """Numero de una celda: 1234.5, '1.234,5', '1,234.5', '-', '' -> float o None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if (isinstance(v, float) and math.isnan(v)) else float(v)
    s = str(v).strip().replace("\xa0", "").replace(" ", "").replace("$", "")
    if not s or s in ("-", "--", "N/A", "NA"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".") if not re.match(r"^-?\d{1,3}(,\d{3})+$", s) else s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def fecha(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 30000 < v < 80000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    s = str(v or "").strip()
    if not s:
        return None
    for f in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d.%m.%Y", "%Y%m%d"):
        try:
            return dt.datetime.strptime(s[:10], f).date()
        except ValueError:
            pass
    return None


def fecha_en_texto(texto):
    """'Contratos vigentes a miercoles 18 de noviembre de 2026' -> date."""
    t = ascii_txt(texto).lower()
    m = re.search(r"(\d{1,2})\s+de\s+([a-z]+)\s+(?:de|del)\s+(\d{4})", t)
    if m and m.group(2) in MESES:
        try:
            return dt.date(int(m.group(3)), MESES[m.group(2)], int(m.group(1)))
        except ValueError:
            return None
    return fecha(t)


def fecha_en_nombre(nombre):
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", nombre) or re.search(r"(\d{2})[-_.](\d{2})[-_.](\d{4})", nombre)
    if not m:
        return None
    a, b, c = m.groups()
    try:
        return dt.date(int(a), int(b), int(c)) if len(a) == 4 else dt.date(int(c), int(b), int(a))
    except ValueError:
        return None


def habil(d):
    return d.weekday() < 5 and d not in FERIADOS_CL


def dias_habiles(desde, hasta):
    d, salida = desde, []
    while d <= hasta:
        if habil(d):
            salida.append(d)
        d += dt.timedelta(days=1)
    return salida


def ftxt(d):
    return d.strftime("%d-%m-%Y") if d else ""


def redondear(x):
    if x is None:
        return None
    return int(math.floor(x + 0.5)) if x >= 0 else -int(math.floor(-x + 0.5))


def mediana(xs):
    xs = sorted(xs)
    if not xs:
        return None
    n = len(xs)
    return xs[n // 2] if n % 2 else (xs[n // 2 - 1] + xs[n // 2]) / 2.0


def log_ratio(a, b):
    if not a or not b:
        return None
    return math.log10(abs(a) / abs(b))


def limpiar_nombre(t, largo=70):
    t = ascii_txt(t)
    t = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", t)
    t = re.sub(r"\s+", " ", t).strip(" .")
    return (t[:largo].rstrip(" .") or "sin asunto")


def ruta_larga(p):
    """En Windows, rutas de mas de 259 caracteres necesitan el prefijo \\\\?\\ para abrirlas."""
    s = str(p)
    if os.name == "nt" and len(s) > 240 and not s.startswith("\\\\?\\"):
        return Path("\\\\?\\" + os.path.abspath(s))
    return Path(s)


# ----------------------------------------------------------------------------------------------- lectura de Excel
def leer_filas(ruta, max_filas=None):
    """Filas (listas) de la primera hoja de un xlsx/xlsm o de un csv."""
    ruta = Path(ruta)
    if ruta.suffix.lower() == ".csv":
        import csv
        crudo = ruta_larga(ruta).read_bytes()
        for cod in ("utf-8-sig", "latin-1"):
            try:
                texto = crudo.decode(cod)
                break
            except UnicodeDecodeError:
                continue
        muestra = texto[:4000]
        sep = ";" if muestra.count(";") >= muestra.count(",") else ","
        filas = []
        for i, f in enumerate(csv.reader(texto.splitlines(), delimiter=sep)):
            if max_filas and i >= max_filas:
                break
            filas.append(f)
        return filas
    import openpyxl
    wb = openpyxl.load_workbook(str(ruta_larga(ruta)), read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        filas = []
        vacias = 0
        for i, f in enumerate(ws.iter_rows(values_only=True)):
            if max_filas and i >= max_filas:
                break
            f = list(f)
            if any(v is not None and str(v).strip() for v in f):
                vacias = 0
            else:
                vacias += 1
                if vacias > 200:
                    break
            filas.append(f)
        return filas
    finally:
        wb.close()


def mapa_encabezado(fila):
    return {clave(v): j for j, v in enumerate(fila) if v is not None and clave(v)}


def tomar(mapa, *nombres):
    for n in nombres:
        j = mapa.get(clave(n))
        if j is not None:
            return j
    return None


# ----------------------------------------------------------------------------------------------- reportes Santander
class ReporteBanco:
    """REPORTE MTM FORWARD / SWAP AFP CUPRUM: una tabla por fondo ('Fondo Tipo A'...)."""

    def __init__(self, ruta, filas):
        self.ruta = Path(ruta)
        self.tipo = None
        self.emision = self.cob = None
        self.usd = self.uf = None
        self.ops = []
        enc, fondo = None, None
        for i, fila in enumerate(filas):
            celdas = [v for v in fila if v is not None and str(v).strip()]
            texto = " ".join(str(v) for v in celdas)
            t = clave(texto)
            if not texto:
                continue
            if enc is None or len(celdas) <= 2:
                if "forward" in t and "estadodecuenta" in t:
                    self.tipo = "FWD"
                elif "swap" in t and ("estadodecuenta" in t or "operaciones" in t):
                    self.tipo = self.tipo or "SWAP"
                if t.startswith("santiago") and self.emision is None:
                    self.emision = fecha_en_texto(texto)
                if "vigentesa" in t and self.cob is None:
                    self.cob = fecha_en_texto(texto)
                if "tiposdecambio" in t:
                    m = re.search(r"USD\s*=\s*([\d\.,]+)", texto, re.I)
                    self.usd = num(m.group(1)) if m else self.usd
                    m = re.search(r"UF\s*=\s*([\d\.,]+)", texto, re.I)
                    self.uf = num(m.group(1)) if m else self.uf
                m = re.match(r"fondotipo([a-e])$", t)
                if m:
                    fondo = m.group(1).upper()
                    enc = None
                    continue
            mapa = mapa_encabezado(fila)
            if "nmdr" in mapa or "numerooperacion" in mapa:
                enc = mapa
                if self.tipo is None:
                    self.tipo = "FWD" if "nmdr" in mapa else "SWAP"
                continue
            if enc is None or fondo is None:
                continue
            jid = tomar(enc, "N MDR", "NUMERO OPERACION")
            if jid is None or jid >= len(fila) or fila[jid] is None or not str(fila[jid]).strip():
                continue
            g = lambda *n: (fila[tomar(enc, *n)] if tomar(enc, *n) is not None and tomar(enc, *n) < len(fila)
                            else None)
            ta, tp = num(g("TASA ACTIVA")), num(g("TASA PASIVA"))
            op = dict(fondo=fondo, id=str(g("N MDR", "NUMERO OPERACION")).strip(), tipo_op=g("TIPO OPERACION"),
                      trade=fecha(g("FECHA TRADE")), inicio=fecha(g("FEC. INICIO", "FECHA INICIO")),
                      venc=fecha(g("FEC. VENCIMIENTO", "FECHA VENCIMIENTO")),
                      moneda=str(g("MONEDA") or "").strip().upper(), nominal=num(g("NOMINAL")),
                      strike=num(g("PRECIO EJERCICIO")), tasa=(ta if ta else tp),
                      mon_act=g("MONEDA ACTIVA"), mtm_act=num(g("MTM ACTIVA")),
                      mon_pas=g("MONEDA PASIVA"), mtm_pas=num(g("MTM PASIVA")),
                      mtm=num(g("MTM NETO CLP", "MTM NETO")), fila=i + 1, reporte=self)
            self.ops.append(op)
        if self.emision is None:
            self.emision = fecha_en_nombre(self.ruta.name)
        if self.cob is None and self.emision is not None:
            d = self.emision - dt.timedelta(days=1)
            while not habil(d):
                d -= dt.timedelta(days=1)
            self.cob = d

    @staticmethod
    def es(filas):
        for fila in filas[:30]:
            m = mapa_encabezado(fila)
            if ("nmdr" in m and "precioejercicio" in m) or ("numerooperacion" in m and "tasaactiva" in m):
                return True
        return False


# ----------------------------------------------------------------------------------------------- Vmetrix (ID)
class ValorVmetrix:
    """Export de Vmetrix (hoja Reporte): tranDeal, value, simulationName / portfolio, resultDate, counterparty."""

    def __init__(self, ruta, filas):
        self.ruta = Path(ruta)
        self.fecha = None
        self.valores = {}             # (tranDeal, fondo) -> value (pesos)
        self.por_deal = collections.defaultdict(list)
        self.duplicados = 0
        self.std = []                 # filas de Santander con su fila de Excel (para completar el ID)
        self.fila_enc = None          # fila de Excel del encabezado
        self.ultima_col = 0           # ultima columna con algo escrito (en cualquier fila)
        k, enc = None, None
        for i, fila in enumerate(filas[:30]):
            m = mapa_encabezado(fila)
            if "trandeal" in m and "value" in m:
                k, enc = i, m
                break
        if k is None:
            return
        self.fila_enc = k + 1
        self.col_value = tomar(enc, "value") + 1
        self.col_deal = tomar(enc, "tranDeal") + 1
        for fila in filas:
            for j in range(len(fila) - 1, -1, -1):
                if fila[j] is not None and str(fila[j]).strip():
                    self.ultima_col = max(self.ultima_col, j + 1)
                    break
        fechas = collections.Counter()
        for i, fila in enumerate(filas[k + 1:], start=k + 2):
            g = lambda *n: (fila[tomar(enc, *n)] if tomar(enc, *n) is not None and tomar(enc, *n) < len(fila)
                            else None)
            deal = g("tranDeal")
            cp = str(g("counterparty") or "")
            if deal is None or not str(deal).strip():
                continue
            if cp and not cp.upper().startswith(CONTRAPARTE_VMETRIX):
                continue
            try:
                deal = str(int(float(str(deal).strip())))
            except ValueError:
                deal = str(deal).strip()
            fondo = None
            for campo in ("simulationName", "portfolio", "portfolioAladdin"):
                s = str(g(campo) or "").strip().upper()
                m = re.search(r"\bF([A-E])\b", s) or re.search(r"CUPF([A-E])", s)
                if m:
                    fondo = m.group(1)
                    break
            v = num(g("value"))
            if v is None:
                continue
            f = fecha(g("resultDate"))
            if f:
                fechas[f] += 1
            key = (deal, fondo)
            if key in self.valores:
                self.duplicados += 1
                self.valores[key] += v
            else:
                self.valores[key] = v
            self.por_deal[deal].append((fondo, str(g("instrument") or ""), v))
            self.std.append(dict(fila=i, deal=deal, fondo=fondo, value=v, instrument=str(g("instrument") or ""),
                                 moneda=str(g("notionalCurrency") or "").strip().upper(),
                                 lado=str(g("buySell") or "").strip(), trade=fecha(g("tradeDate")),
                                 settle=fecha(g("settleDate")),
                                 codigo=str(g("codigoInstrumentoSpensiones", "codigoInstrumento", "productType")
                                            or "").strip().upper()))
        self.fecha = fechas.most_common(1)[0][0] if fechas else fecha_en_nombre(self.ruta.name)

    def valor(self, deal, fondo):
        deal = str(deal).strip()
        try:
            deal = str(int(float(deal)))
        except ValueError:
            pass
        if (deal, fondo) in self.valores:
            return self.valores[(deal, fondo)], ""
        filas = self.por_deal.get(deal) or []
        if len(filas) == 1 and filas[0][0] is None:
            return filas[0][2], "sin fondo en Vmetrix"
        if filas:
            return None, "en Vmetrix el tranDeal %s es de otro fondo (%s)" % (
                deal, ", ".join(sorted({str(f[0]) for f in filas})))
        return None, "tranDeal %s no esta en el archivo de Vmetrix" % deal

    @staticmethod
    def es(filas):
        for fila in filas[:30]:
            m = mapa_encabezado(fila)
            if "trandeal" in m and "value" in m:
                return True
        return False


# ----------------------------------------------------------------------------------------------- D-2.16
# Nombres de columna del D-2.16 original y del consolidado (fecha_informe, fondo, serie, ejercicio_contrato, ...)
COLS_D216 = {"fecha": ("FECHA_INFORME",), "fondo": ("EMP_CODIGO", "fondo"), "external": ("EXTERNAL_ID",),
             "deal": ("VM_TRAN_DEAL", "tranDeal"), "instrumento": ("INS_INSTRUMENTO", "tipo_instrumento"),
             "serie": ("SER_SERIE", "serie"),
             "precio": ("PRECIO_EJERCICIO_CONTRATO", "ejercicio_contrato", "precio_ejercicio"),
             "suscripcion": ("FECHA_SUSCRIPCION",), "unidades": ("UNIDADES",),
             "tasa_fondo": ("TASA_FONDO", "tasa_pactada_fondo"),
             "tasa_cp": ("TASA_CONTRAPARTE", "tasa_pactada_contraparte"), "tc": ("TIPO_CAMBIO",),
             "sp": ("VALORIZACION_SP", "valorizacion_superintendencia"),
             "afp": ("VALORIZACION_AFP", "valorizacion_administradora", "valorizacion_administradora_fondos"),
             "cp": ("VALORIZACION_CONTRAPARTE",), "archivo": ("archivo_xml",), "hoja": ("numero_hoja",),
             "linea": ("numero_linea",)}
# si el nombre no es exacto: partes que debe contener (ej. 'valorizacion_superintendencia_pensiones')
COLS_D216_PARECIDO = {"sp": ("valoriz", "superint"), "afp": ("valoriz", "administr"), "cp": ("valoriz", "contrapart"),
                      "tasa_fondo": ("tasa", "fondo"), "tasa_cp": ("tasa", "contrapart"),
                      "precio": ("ejercicio",), "instrumento": ("instrumento",), "suscripcion": ("suscrip",)}


def columnas_d216(m):
    col = {c: tomar(m, *n) for c, n in COLS_D216.items() if tomar(m, *n) is not None}
    for c, partes in COLS_D216_PARECIDO.items():
        if c not in col:
            j = next((j for k, j in sorted(m.items(), key=lambda kv: kv[1])
                      if all(pp in k for pp in partes) and j not in col.values()), None)
            if j is not None:
                col[c] = j
    return col


def es_encabezado_d216(m):
    col = columnas_d216(m)
    return all(c in col for c in ("fecha", "serie", "cp", "sp", "unidades")) and ("afp" in col or "deal" in col)


class D216:
    def __init__(self, ruta, filas):
        self.ruta = Path(ruta)
        self.fila_enc, self.col, self.filas = None, {}, []
        self.ultima_col = 0
        for i, fila in enumerate(filas[:15]):
            m = mapa_encabezado(fila)
            if es_encabezado_d216(m):
                self.fila_enc = i + 1
                self.col = columnas_d216(m)
                self.ultima_col = max(j + 1 for j in m.values())
                break
        if self.fila_enc is None:
            return
        for i, fila in enumerate(filas[self.fila_enc:], start=self.fila_enc + 1):
            x = {c: (fila[j] if j < len(fila) else None) for c, j in self.col.items()}
            if not str(x.get("serie") or "").strip():
                continue
            x["fila"] = i
            x["T"] = fecha(x.get("fecha"))
            x["_d216"] = self
            self.filas.append(x)
            for j in range(len(fila) - 1, self.ultima_col - 1, -1):
                if fila[j] is not None and str(fila[j]).strip():
                    self.ultima_col = j + 1
                    break
        self.consolidado = len(self.fechas()) > 1

    def fechas(self):
        return sorted({x["T"] for x in self.filas if x["T"]})

    @staticmethod
    def es(filas):
        return any(es_encabezado_d216(mapa_encabezado(fila)) for fila in filas[:15])


def es_santander(x):
    return str(x.get("serie") or "").strip().upper().startswith(PREFIJO_SERIE)


def datos_serie(x):
    """De la fila del D-2.16: tipo (FWD/SWAP), moneda, vencimiento, inicio, tasa."""
    serie = str(x.get("serie") or "").upper()
    inst = str(x.get("instrumento") or "").upper()
    swap = inst.startswith("SNT") or bool(str(x.get("tasa_fondo") or "").strip()) or \
        bool(str(x.get("tasa_cp") or "").strip())
    resto = serie[len(PREFIJO_SERIE):] if serie.startswith(PREFIJO_SERIE) else serie
    uf = bool(re.search(r"\bUF\b", serie)) or resto.startswith("UF") or "FIJAUF" in \
        (str(x.get("tasa_fondo") or "") + str(x.get("tasa_cp") or "")).upper().replace(" ", "")
    moneda = "CLF" if uf else ("USD" if "US$" in serie or "USD" in serie else ("CLP" if swap else None))
    venc = inicio = None
    m = re.search(r"(\d{6})(\d{6})?(?!\d)", serie.replace("US$", " "))
    if m:
        try:
            venc = dt.date(2000 + int(m.group(1)[:2]), int(m.group(1)[2:4]), int(m.group(1)[4:6]))
        except ValueError:
            venc = None
        if m.group(2):
            try:
                inicio = dt.date(2000 + int(m.group(2)[:2]), int(m.group(2)[2:4]), int(m.group(2)[4:6]))
            except ValueError:
                inicio = None
    tasa = None
    for campo in ("tasa_fondo", "tasa_cp"):
        m = re.search(r"FIJA\w*\s*([+-]?\d+[\.,]\d+)", str(x.get(campo) or ""), re.I)
        if m:
            tasa = num(m.group(1))
    return dict(tipo="SWAP" if swap else "FWD", moneda=moneda, venc=venc, inicio=inicio, tasa=tasa)


# ----------------------------------------------------------------------------------------------- pareo D-2.16 <-> banco
def puntaje(x, dx, op):
    """None si no pueden ser el mismo contrato; si no, menor = mas parecido."""
    if op["reporte"].tipo != dx["tipo"]:
        return None
    if str(x.get("fondo") or "").strip().upper()[-1:] != op["fondo"]:
        return None
    if dx["moneda"] and op["moneda"] and dx["moneda"] != op["moneda"]:
        return None
    n1, n2 = num(x.get("unidades")), op["nominal"]
    if not n1 or not n2 or abs(abs(n1) - abs(n2)) > max(1.0, abs(n1) * 0.001):
        return None
    if not dx["venc"] or not op["venc"]:
        return None
    dias = abs((dx["venc"] - op["venc"]).days)
    if dias > 7:
        return None
    p = dias * 10.0
    if dx["tipo"] == "FWD":
        k1, k2 = num(x.get("precio")), op["strike"]
        if k1 and k2:
            p += min(abs(k1 - k2) / abs(k2) * 2000.0, 50.0)
    else:
        if dx["tasa"] is not None and op["tasa"]:
            p += min(abs(dx["tasa"] - op["tasa"]) * 100.0, 50.0)
        if dx["inicio"] and op["inicio"]:
            p += min(abs((dx["inicio"] - op["inicio"]).days), 30)
    s1 = fecha(x.get("suscripcion"))
    s2 = op["trade"] or op["inicio"]
    if s1 and s2:
        p += min(abs((s1 - s2).days), 30) * 0.2
    return p


def parear(filas, ops):
    """Asignacion uno a uno por menor puntaje. -> ({id(x): (op, puntaje, empate)}, filas sin pareja, ops libres)."""
    cand = []
    datos = {id(x): datos_serie(x) for x in filas}
    por_clave = collections.defaultdict(list)
    for op in ops:
        por_clave[(op["fondo"], op["reporte"].tipo)].append(op)
    for x in filas:
        dx = datos[id(x)]
        f = str(x.get("fondo") or "").strip().upper()[-1:]
        for op in por_clave.get((f, dx["tipo"]), []):
            p = puntaje(x, dx, op)
            if p is not None:
                cand.append((p, id(x), id(op), x, op))
    cand.sort(key=lambda c: (c[0], c[1], c[2]))
    usados_x, usados_op, pares = set(), set(), {}
    mejores = collections.defaultdict(list)
    for p, ix, iop, x, op in cand:
        mejores[ix].append(p)
    for p, ix, iop, x, op in cand:
        if ix in usados_x or iop in usados_op:
            continue
        usados_x.add(ix)
        usados_op.add(iop)
        ps = sorted(mejores[ix])
        pares[ix] = (op, p, len(ps) > 1 and abs(ps[1] - ps[0]) < 1e-9)
    sin_x = [x for x in filas if id(x) not in pares]
    libres = [op for op in ops if id(op) not in usados_op]
    return pares, sin_x, libres


# ----------------------------------------------------------------------------------------------- inventario
class Inventario:
    def __init__(self, usar_memoria=True):
        self.usar_memoria = usar_memoria
        self.bancos = collections.defaultdict(list)     # (tipo, cob) -> [ReporteBanco]
        self.vmetrix = collections.defaultdict(list)    # fecha -> [ValorVmetrix]
        self.d216 = []
        self.ignorados = []
        self.errores = []
        self.catalogo = []
        self.vistos = set()
        self.d216_por_fecha = {}

    def catalogar(self, raices, salida=None):
        """Primera pasada rapida: reconoce cada archivo leyendo solo sus primeras filas y saca su fecha (cierre del
        reporte del banco, fecha de Vmetrix o FECHA_INFORME del D-2.16). Lo pesado se lee despues, solo para las
        fechas que se van a procesar.
        Lo que ya reviso en una corrida anterior (mismo archivo, mismo tamano y fecha de modificacion) no lo vuelve a
        abrir: lo saca de oficio_santander_catalogo.json."""
        memoria = leer_memoria()        # se actualiza siempre; con --revisar-todo solo no se usa para reconocer
        conocida = memoria if self.usar_memoria else {}
        # 1) listar (rapido: no abre nada)
        lista = []
        en_nube = 0
        for raiz in raices:
            raiz = Path(raiz)
            decir("  %s" % raiz)
            if not raiz.exists():
                decir("      (no existe)")
                continue
            archivos = [raiz] if raiz.is_file() else sorted(raiz.rglob("*"))
            k = nube = 0
            for p in archivos:
                if not p.is_file() or p.name.startswith(("~$", ".")):
                    continue
                if p.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
                    continue
                if "resultadooficio" in clave(str(p.parent)) or \
                        "resultadovalorizacioncontraparte" in clave(str(p.parent)) or \
                        "valorizacion contraparte" in p.name.lower() or \
                        (salida is not None and str(p).startswith(str(salida))):
                    continue
                if "corregido" in p.name.lower() or "_respaldo" in str(p.parent).lower():
                    continue
                try:
                    real = str(p.resolve())
                except OSError:
                    real = str(p)
                if real in self.vistos:
                    continue
                self.vistos.add(real)
                try:
                    st = os.stat(str(p))
                    huella = "%d|%d" % (st.st_size, int(st.st_mtime))
                except OSError:
                    huella = ""
                ya = conocida.get(real)
                ya = ya if (ya and huella and ya.get("huella") == huella) else None
                if ya is None and en_la_nube(p):
                    nube += 1
                lista.append((p, real, huella, ya))
                k += 1
            en_nube += nube
            decir("      %d archivos Excel%s" % (k, (" (%d solo en la nube)" % nube) if nube else ""))
        if len(lista) > MAX_ARCHIVOS:
            decir("  Aviso: hay %d archivos; reviso solo los primeros %d." % (len(lista), MAX_ARCHIVOS))
            lista = lista[:MAX_ARCHIVOS]
        por_abrir = [x for x in lista if x[3] is None]
        if lista:
            decir("  Total: %d archivos; %d ya revisados en una corrida anterior, %d por abrir." % (
                len(lista), len(lista) - len(por_abrir), len(por_abrir)))
        if en_nube:
            decir("  %d estan solo en la nube: Windows los descarga al abrirlos, la primera vez tarda (los D-2.16 "
                  "pesan ~10 MB)." % en_nube)
            decir("  Para la proxima: clic derecho en la carpeta > 'Mantener siempre en este dispositivo'.")
        # 2) reconocer: lo ya conocido sale de la memoria; el resto se abre (solo las primeras filas)
        for p, real, huella, ya in lista:
            if ya is not None:
                if ya.get("tipo") == "ignorado":
                    self.ignorados.append((p, ya.get("motivo") or "no es un archivo que use esta script"))
                else:
                    self.catalogo.append(dict(ruta=p, tipo=ya.get("tipo"), fecha=fecha(ya.get("fecha")),
                                              sub=ya.get("sub")))
        t0 = time.time()
        with Latido() as latido:
            for n, (p, real, huella, ya) in enumerate(por_abrir, start=1):
                latido.leyendo(p)
                try:
                    muestra = leer_filas(p, max_filas=40)
                    if ReporteBanco.es(muestra):
                        r = ReporteBanco(p, muestra)
                        e = dict(ruta=p, tipo="banco", fecha=r.cob, sub=r.tipo)
                    elif D216.es(muestra):
                        fs = D216(p, muestra).fechas()
                        e = dict(ruta=p, tipo="d216", fecha=fs[0] if fs else None, sub=None)
                    elif ValorVmetrix.es(muestra):
                        e = dict(ruta=p, tipo="vm", fecha=ValorVmetrix(p, muestra).fecha, sub=None)
                    else:
                        e = None
                        self.ignorados.append((p, "no es un archivo que use esta script"))
                    if e is not None:
                        self.catalogo.append(e)
                    if huella:
                        memoria[real] = dict(huella=huella, tipo=e["tipo"] if e else "ignorado",
                                             fecha=e["fecha"].isoformat() if (e and e["fecha"]) else None,
                                             sub=e["sub"] if e else None)
                except Exception as ex:
                    self.errores.append((p, "%s: %s" % (type(ex).__name__, ex)))
                latido.leyendo(None)
                if n % 25 == 0 or n == len(por_abrir):
                    paso = time.time() - t0
                    falta = paso / n * (len(por_abrir) - n)
                    decir("    ... %d de %d abiertos (%s%s)" % (n, len(por_abrir), durar(paso),
                                                             ("; faltan ~%s" % durar(falta)) if n < len(por_abrir)
                                                             else ""))
                if n % 25 == 0:
                    guardar_memoria(memoria)     # si se corta, lo revisado no se pierde
        if por_abrir:
            guardar_memoria(memoria)

    def fechas(self, tipo, sub=None):
        fs = {e["fecha"] for e in self.catalogo if e["tipo"] == tipo and e["fecha"] and
              (sub is None or e["sub"] == sub)}
        if tipo == "d216":
            fs |= {T for d in self.d216 for T in d.fechas()}      # todas las fechas de un consolidado ya leido
        return sorted(fs)

    def leer_consolidados(self):
        """Lee completo el D-2.16 que no es de un solo dia (el consolidado), para saber todas sus fechas."""
        lista = [e for e in self.catalogo if e["tipo"] == "d216" and not e.get("leido") and
                 fecha_en_nombre(e["ruta"].name) is None]
        if not lista:
            return
        decir("  Leyendo %s (puede tardar un par de minutos)..." % ", ".join(e["ruta"].name for e in lista))
        t0 = time.time()
        with Latido() as latido:
            for e in lista:
                e["leido"] = True
                latido.leyendo(e["ruta"])
                try:
                    d = D216(e["ruta"], leer_filas(e["ruta"]))
                    if d.filas:
                        self.d216.append(d)
                        decir("    %s: %d filas (%d de Santander), %d fechas_informe" % (
                            e["ruta"].name, len(d.filas), sum(1 for x in d.filas if es_santander(x)),
                            len(d.fechas())))
                except Exception as ex:
                    self.errores.append((e["ruta"], "%s: %s" % (type(ex).__name__, ex)))
                latido.leyendo(None)
        decir("  Leido en %s." % durar(time.time() - t0))

    def cargar(self, rango_d216, rango_cob):
        """Lee completos solo los archivos de las fechas a procesar (los que no tienen fecha, siempre)."""
        def dentro(f, rango):
            return f is None or rango[0] <= f <= rango[1]
        pendientes = [e for e in self.catalogo if not e.get("leido")]
        leer = []
        for e in pendientes:
            if e["tipo"] == "banco" and not dentro(e["fecha"], rango_cob):
                continue
            if e["tipo"] == "vm":
                continue        # los ID de Vmetrix ya no se usan
            if e["tipo"] == "d216" and not dentro(e["fecha"], rango_d216) and \
                    fecha_en_nombre(e["ruta"].name) == e["fecha"]:
                continue        # D-2.16 diario de otra fecha (uno con varias fechas se lee igual)
            leer.append(e)
        if leer:
            decir("  %d archivos por leer completos." % len(leer))
        t0 = time.time()
        latido = Latido().__enter__()
        for k, e in enumerate(leer, start=1):
            p = e["ruta"]
            e["leido"] = True
            latido.leyendo(p)
            if k > 1 and (k % 5 == 0 or k == len(leer)):
                paso = time.time() - t0
                decir("    ... leyendo %d de %d (%s; faltan ~%s)" % (k, len(leer), durar(paso),
                                                                     durar(paso / (k - 1) * (len(leer) - k + 1))))
            try:
                if e["tipo"] == "banco":
                    r = ReporteBanco(p, leer_filas(p))
                    if r.ops and r.cob:
                        self.bancos[(r.tipo, r.cob)].append(r)
                    else:
                        self.ignorados.append((p, "reporte de Santander sin operaciones o sin fecha"))
                elif e["tipo"] == "d216":
                    d = D216(p, leer_filas(p))
                    if d.filas:
                        self.d216.append(d)
                else:
                    v = ValorVmetrix(p, leer_filas(p))
                    if v.fecha and v.valores:
                        self.vmetrix[v.fecha].append(v)
                    else:
                        self.ignorados.append((p, "Vmetrix sin filas de %s o sin fecha" % CONTRAPARTE_VMETRIX))
            except Exception as ex:
                self.errores.append((p, "%s: %s" % (type(ex).__name__, ex)))
            latido.leyendo(None)
        latido.__exit__()
        if leer:
            decir("  Leidos %d archivos en %s." % (len(leer), durar(time.time() - t0)))
        return self.depurar()

    def depurar(self):
        """Si un mismo dia esta dos veces (copias en dos carpetas), se queda con uno y lo informa."""
        avisos = []
        for k, lista in self.bancos.items():
            if len(lista) > 1:
                lista.sort(key=lambda r: (len(r.ops), r.emision or dt.date.min, r.ruta.stat().st_mtime),
                           reverse=True)
                firmas = {tuple(sorted((o["fondo"], o["id"], o["mtm"]) for o in r.ops)) for r in lista}
                if len(firmas) > 1:
                    avisos.append("Santander %s cierre %s: %d archivos distintos; se usa %s" % (
                        k[0], ftxt(k[1]), len(lista), lista[0].ruta.name))
                del lista[1:]
        for f, lista in self.vmetrix.items():
            if len(lista) > 1:
                lista.sort(key=lambda v: (len(v.valores), v.ruta.stat().st_mtime), reverse=True)
                if len({tuple(sorted(v.valores.items())) for v in lista}) > 1:
                    avisos.append("Vmetrix %s: %d archivos distintos; se usa %s" % (ftxt(f), len(lista),
                                                                                    lista[0].ruta.name))
                del lista[1:]
        por_fecha = collections.defaultdict(list)
        for d in self.d216:
            for T in d.fechas():
                por_fecha[T].append(d)
        self.d216_por_fecha = {}
        for T, lista in por_fecha.items():
            lista.sort(key=lambda d: (d.consolidado, sum(1 for x in d.filas if x["T"] == T and es_santander(x)),
                                      d.ruta.stat().st_mtime), reverse=True)
            if len(lista) > 1:
                avisos.append("D-2.16 del %s esta en %d archivos; se usa %s" % (ftxt(T), len(lista),
                                                                               lista[0].ruta.name))
            self.d216_por_fecha[T] = lista[0]
        return avisos

    def banco(self, tipo, cob):
        lista = self.bancos.get((tipo, cob))
        return lista[0] if lista else None

    def cobs(self):
        return sorted({c for (t, c) in self.bancos})

    def ops_de(self, cob):
        ops = []
        for tipo in ("FWD", "SWAP"):
            r = self.banco(tipo, cob)
            if r:
                ops += r.ops
        return ops

    def vm(self, f):
        lista = self.vmetrix.get(f)
        return lista[0] if lista else None


# ----------------------------------------------------------------------------------------------- calibracion
def calibrar(pares, nombre, factores=(0.001, 1.0), signo_defecto=1, contra="SP"):
    """pares = [(valor_crudo, valorizacion_sp_miles)]. Elige factor (unidad) y signo que mejor calzan con la SP.
    -> (factor, signo, texto)."""
    utiles = [(v, sp) for v, sp in pares if v and sp and abs(sp) >= 100]
    if len(utiles) < 5:
        return factores[0], signo_defecto, "%s: pocos datos para calibrar (%d); se usa factor %s y signo %+d" % (
            nombre, len(utiles), factores[0], signo_defecto)
    mejor = None
    for f in factores:
        err = mediana([abs(math.log10(abs(v * f) / abs(sp))) for v, sp in utiles])
        if mejor is None or err < mejor[1]:
            mejor = (f, err)
    f = mejor[0]
    igual = sum(1 for v, sp in utiles if (v > 0) == (sp > 0))
    signo = 1 if igual >= len(utiles) / 2.0 else -1
    acuerdo = igual if signo == 1 else len(utiles) - igual
    return f, signo, "%s: unidad x%s (error mediano %.1f%% vs %s), signo %+d (%d de %d contratos con el signo de %s)" \
        % (nombre, {0.001: "1/1000", 1000.0: "1000"}.get(f, "1"), (10 ** mejor[1] - 1) * 100, contra, signo, acuerdo,
           len(utiles), contra)


# ----------------------------------------------------------------------------------------------- proceso
class Proceso:
    def __init__(self, args, inv):
        self.args, self.inv = args, inv
        self.calib = {}
        self.dias = {}          # T -> dict(cob, pares, sin_x, libres, filas, ...)
        self.avisos = []
        self.corte, self.corte_txt = None, ""

    def filas_std(self, T):
        d = self.inv.d216_por_fecha.get(T)
        return [x for x in d.filas if x["T"] == T and es_santander(x)] if d else []

    def corte_garantias(self):
        """Fecha desde la que los contratos tienen garantia (umbral). Si no se indica, el primer contrato de Santander
        del D-2.16 cuyo INS_INSTRUMENTO parte con FAMILIA_GARANTIAS."""
        if self.args.desde_garantias:
            self.corte, self.corte_txt = self.args.desde_garantias, "indicado con --desde-garantias"
            return
        fechas = []
        for d in self.inv.d216:
            for x in d.filas:
                if es_santander(x) and str(x.get("instrumento") or "").strip().upper().startswith(FAMILIA_GARANTIAS):
                    f = fecha(x.get("suscripcion"))
                    if f:
                        fechas.append(f)
        if fechas:
            self.corte = min(fechas)
            self.corte_txt = ("deducido del D-2.16: primer contrato con INS_INSTRUMENTO %s* (%s). Supuesto: "
                              "confirmalo con el contrato de garantias" % (FAMILIA_GARANTIAS, ftxt(self.corte)))
        else:
            self.corte, self.corte_txt = dt.date(2026, 10, 6), "por defecto (06-10-2026): no se pudo deducir"

    def con_garantia_op(self, op):
        f = op["trade"] or op["inicio"]
        return bool(self.corte and f and f >= self.corte)

    def con_garantia_x(self, x):
        f = fecha(x.get("suscripcion"))
        return bool(self.corte and f and f >= self.corte)

    def calibrar_todo(self):
        """Control del signo y la unidad contra valorizacion_superintendencia, con los pares de los dias ya
        procesados (no vuelve a parear)."""
        datos = collections.defaultdict(list)
        for T, dia in self.dias.items():
            for x in dia["filas"]:
                op = dia["res"][id(x)].get("op")
                if op is not None and op["mtm"] is not None:
                    datos[op["reporte"].tipo].append((op["mtm"], num(x.get("sp"))))
        # el valor es fijo (MTM NETO CLP x -1 / 1000); la calibracion contra la SP solo controla que calce
        for tipo in ("FWD", "SWAP"):
            f, sg, txt = calibrar(datos[tipo], "Santander %s" % tipo, signo_defecto=SIGNO_SANTANDER)
            ok = len(datos[tipo]) < 5 or (f == FACTOR_SANTANDER and sg == SIGNO_SANTANDER)
            self.calib[tipo] = (FACTOR_SANTANDER, SIGNO_SANTANDER,
                                "MTM NETO CLP x %d / 1000. Control contra la SP -> %s%s" % (
                                    SIGNO_SANTANDER, txt, "" if ok else "  <<< NO CALZA: REVISAR"))
            if not ok:
                self.avisos.append("Santander %s: el control contra la SP no calza con x -1 / 1000 (%s)" % (tipo, txt))
        if self.inv.d216_por_fecha:
            for k in ("FWD", "SWAP"):
                decir("  Santander %s: %s" % (k, self.calib[k][2]))
        else:
            decir("  (no hay D-2.16: no aplica)")

    def valor_banco(self, op):
        """MTM NETO CLP del banco (desde su lado, en pesos) -> lado del fondo en miles de pesos."""
        return op["mtm"] * FACTOR_SANTANDER * SIGNO_SANTANDER if op["mtm"] is not None else None

    def cob_de_carpeta(self, T):
        """Como el Informe Diario: el reporte que llego el dia T (carpeta AAAA-MM-DD de ese dia, o emitido ese
        dia). -> cierre de ese reporte o None."""
        nombre = T.strftime("%Y-%m-%d")
        for prueba in (lambda r: r.ruta.parent.name == nombre, lambda r: r.emision == T):
            for (tipo, cob), lista in sorted(self.inv.bancos.items(), key=lambda kv: kv[0][1]):
                if lista and prueba(lista[0]):
                    return cob
        return None

    def valor_vm(self, v):
        f, s, _ = self.calib.get("VM", (0.001, 1, ""))
        return v * f * s if v is not None else None

    def elegir_cob(self, T, filas):
        """Cierre del reporte del banco para el D-2.16 de fecha T: entre los dos ultimos cierres hasta T, el que pareo
        mas contratos y calza mejor con VALORIZACION_SP; si empatan, el del dia habil anterior."""
        if self.args.cierre == "carpeta":
            cob = self.cob_de_carpeta(T)
            if cob:
                return cob, "reporte de la carpeta del %s (cierre %s), como el Informe Diario" % (ftxt(T), ftxt(cob))
        cands = [c for c in self.inv.cobs() if c <= T][-2:]
        if self.args.cierre == "carpeta":
            cands = [c for c in cands if c < T][-1:] or cands[-1:]
            if cands:
                return cands[0], "no hay carpeta del %s con reportes: se usa el cierre anterior (%s)" % (
                    ftxt(T), ftxt(cands[0]))
        if self.args.cierre == "mismo":
            cands = [c for c in cands if c == T] or cands[-1:]
        elif self.args.cierre == "anterior":
            cands = [c for c in cands if c < T][-1:] or cands[-1:]
        if not cands:
            return None, "no hay reporte de Santander con cierre hasta el %s" % ftxt(T)
        if len(cands) == 1:
            return cands[0], ("unico reporte disponible" if self.args.cierre == "auto"
                              else "fijado con --cierre %s" % self.args.cierre)
        notas, evaluados = [], []
        for cob in cands:
            pares, _, _ = parear(filas, self.inv.ops_de(cob))
            err = []
            for x in filas:
                pr = pares.get(id(x))
                sp = num(x.get("sp"))
                if pr and sp and abs(sp) >= 1000:
                    v = self.valor_banco(pr[0])
                    if v:
                        err.append(abs(math.log10(abs(v) / abs(sp))) if v * sp > 0 else 1.0)
            e = mediana(err)
            evaluados.append((cob, len(pares), e))
            notas.append("cierre %s: %d pareados, diferencia mediana con la SP %s" % (
                ftxt(cob), len(pares), "%.1f%%" % ((10 ** e - 1) * 100) if e is not None else "-"))
        maximo = max(n for c, n, e in evaluados)
        utiles = [x for x in evaluados if x[1] >= 0.8 * maximo]
        utiles.sort(key=lambda x: (9 if x[2] is None else round(x[2], 3), x[0]))
        elegido = utiles[0][0]
        if len(utiles) > 1 and utiles[1][2] is not None and utiles[0][2] is not None and \
                abs(utiles[1][2] - utiles[0][2]) < 0.002:
            elegido = min(utiles[0][0], utiles[1][0])
        return elegido, "; ".join(notas)

    def procesar_dias(self, desde, hasta):
        fechas = [T for T in sorted(self.inv.d216_por_fecha) if desde <= T <= hasta]
        t0 = time.time()
        for k, T in enumerate(fechas, start=1):
            try:
                self.procesar_dia(T)
                dia = self.dias.get(T)
                if dia:
                    n = len(dia["filas"])
                    con = sum(1 for r in dia["res"].values() if r["cp_corr"] is not None)
                    paso = time.time() - t0
                    decir("    %s (%d de %d): %d contratos Santander | reporte cierre %s | con MTM %d | sin pareja %d"
                          " | banco no usado %d%s" % (
                              ftxt(T), k, len(fechas), n, ftxt(dia["cob"]), con, n - con, len(dia["libres"]),
                              ("  [faltan ~%s]" % durar(paso / k * (len(fechas) - k))) if k < len(fechas) and
                              k % 10 == 0 else ""))
            except Exception as ex:
                self.dias.pop(T, None)
                self.avisos.append("El D-2.16 del %s no se pudo procesar: %s" % (ftxt(T), ex))
                decir("    %s: ERROR %s (sigue con las demas fechas)" % (ftxt(T), ex))
                LOG.append(traceback.format_exc())

    def procesar_dia(self, T):
        filas = self.filas_std(T)
        if not filas:
            return
        cob, nota = self.elegir_cob(T, filas)
        pares, sin_x, libres = parear(filas, self.inv.ops_de(cob)) if cob else ({}, list(filas), [])
        vm = None
        res = {}
        for x in filas:
            r = dict(afp_info=num(x.get("afp")), cp_info=num(x.get("cp")), sp=num(x.get("sp")), afp_corr=None,
                     afp_nota="", op=None)
            pr = pares.get(id(x))
            if pr:
                op, p, empate = pr
                r["cp_corr"] = redondear(self.valor_banco(op)) if op["mtm"] is not None else None
                r["op"] = op
                r["cp_nota"] = "N %s (%s cierre %s)%s%s" % (
                    op["id"], op["reporte"].tipo, ftxt(op["reporte"].cob),
                    "" if p < 1 else " | parecido %.0f" % p,
                    " | hay otro contrato igual" if empate else "")
            else:
                r["cp_corr"] = None
                sus = fecha(x.get("suscripcion"))
                venc = datos_serie(x)["venc"]
                if cob and sus and sus >= cob:
                    r["cp_nota"] = "contrato nuevo (suscrito el %s): el banco lo informa en el reporte siguiente" \
                                   % ftxt(sus)
                elif cob and venc and venc <= cob:
                    r["cp_nota"] = "vencio el %s, antes del cierre del reporte del banco (%s)" % (ftxt(venc),
                                                                                               ftxt(cob))
                elif cob:
                    r["cp_nota"] = "el banco no lo informa en su reporte del cierre %s" % ftxt(cob)
                else:
                    r["cp_nota"] = "no hay reporte del banco para esa fecha"
            res[id(x)] = r
        self.dias[T] = dict(cob=cob, nota_cob=nota, filas=filas, res=res, sin_x=sin_x, libres=libres, vm=vm,
                            d216=self.inv.d216_por_fecha[T])


# ----------------------------------------------------------------------------------------------- Excel de salida
def libro():
    import openpyxl
    return openpyxl.Workbook()


def estilos():
    from openpyxl.styles import Font, PatternFill, Alignment
    return dict(enc_font=Font(bold=True, color="FFFFFF"), enc_fill=PatternFill("solid", fgColor="1F3864"),
                titulo=Font(bold=True, size=13), negrita=Font(bold=True),
                rojo=PatternFill("solid", fgColor="F8CBAD"), amarillo=PatternFill("solid", fgColor="FFF2CC"),
                verde=PatternFill("solid", fgColor="E2EFDA"), gris=PatternFill("solid", fgColor="EDEDED"),
                ajuste=Alignment(wrap_text=True, vertical="top"))


def encabezado(ws, cols, anchos=None):
    e = estilos()
    ws.append(cols)
    fila = ws.max_row
    for j in range(1, len(cols) + 1):
        c = ws.cell(fila, j)
        c.font, c.fill, c.alignment = e["enc_font"], e["enc_fill"], e["ajuste"]
    if anchos:
        from openpyxl.utils import get_column_letter
        for j, a in enumerate(anchos, start=1):
            ws.column_dimensions[get_column_letter(j)].width = a
    return fila


def formato_numeros(ws, columnas, desde=2, decimales=False):
    fmt = "#,##0.00;-#,##0.00" if decimales else "#,##0;-#,##0"
    for fila in ws.iter_rows(min_row=desde):
        for j in columnas:
            if j - 1 < len(fila):
                fila[j - 1].number_format = fmt


def guardar(wb, ruta):
    ruta = Path(ruta)
    try:
        wb.save(str(ruta_larga(ruta)))
    except PermissionError:
        alt = ruta.with_name(ruta.stem + "_%s" % dt.datetime.now().strftime("%H%M%S") + ruta.suffix)
        wb.save(str(ruta_larga(alt)))
        decir("  %s estaba abierto: quedo como %s" % (ruta.name, alt.name))
        return alt
    return ruta


# ----------------------------------------------------------------------------------------------- 1. control
def escribir_control(pr, salida, desde, hasta, avisos, ini_n3=None):
    inv = pr.inv
    wb = libro()
    e = estilos()
    ws = wb.active
    ws.title = "Inventario"
    ws.append(["%s - Banco Santander Chile: archivos encontrados por dia" % NUMERO_OFICIO])
    ws["A1"].font = e["titulo"]
    ws.append(["Generado el %s con oficio_santander.py v%s" % (dt.datetime.now().strftime("%d-%m-%Y %H:%M"), VERSION)])
    ws.append([])
    encabezado(ws, ["Dia habil", "D-2.16 (filas Santander)", "Reporte FORWARD (cierre ese dia)",
                    "Reporte SWAP (cierre ese dia)", "Cierre usado para el D-2.16", "Falta"],
               [12, 40, 40, 40, 22, 50])
    fin = max([hasta] + inv.cobs())
    for d in dias_habiles(min(desde, ini_n3 or desde), fin):
        dd = inv.d216_por_fecha.get(d)
        n = len(pr.filas_std(d)) if dd else 0
        fw, sw = inv.banco("FWD", d), inv.banco("SWAP", d)
        falta = []
        if desde <= d <= hasta and not dd:
            falta.append("D-2.16")
        if not fw:
            falta.append("reporte FORWARD")
        if not sw:
            falta.append("reporte SWAP")
        dia = pr.dias.get(d) or {}
        ws.append([ftxt(d), ("%s (%d)" % (dd.ruta.name, n)) if dd else "",
                   fw.ruta.name if fw else "", sw.ruta.name if sw else "", ftxt(dia.get("cob")), ", ".join(falta)])
        if falta:
            ws.cell(ws.max_row, 6).fill = e["amarillo"]
    ws.freeze_panes = "A5"

    wc = wb.create_sheet("Calibracion")
    encabezado(wc, ["Fuente", "Resultado"], [18, 120])
    for k, nombre in (("FWD", "Santander FORWARD"), ("SWAP", "Santander SWAP")):
        if k in pr.calib:
            wc.append([nombre, pr.calib[k][2]])
    wc.append(["Contratos con garantia", "suscritos desde el %s (%s)" % (ftxt(pr.corte), pr.corte_txt)])
    wc.append([])
    wc.append(["Cierre por fecha de D-2.16", ""])
    wc.cell(wc.max_row, 1).font = e["negrita"]
    for T in sorted(pr.dias):
        wc.append([ftxt(T), "usa cierre %s | %s" % (ftxt(pr.dias[T]["cob"]), pr.dias[T]["nota_cob"])])

    wa = wb.create_sheet("Avisos")
    encabezado(wa, ["Aviso"], [140])
    for a in avisos + pr.avisos:
        wa.append([a])
    for p, motivo in inv.errores:
        wa.append(["No se pudo leer %s: %s" % (p, motivo)])
    wi = wb.create_sheet("Archivos ignorados")
    encabezado(wi, ["Archivo", "Motivo"], [110, 50])
    for p, motivo in inv.ignorados:
        wi.append([str(p), motivo])
    return guardar(wb, salida / "Control del proceso.xlsx")


# ----------------------------------------------------------------------------------------------- 2. Anexo N3
def escribir_anexo3(pr, salida, ini, fin, etiqueta):
    inv, args = pr.inv, pr.args
    cobs = [c for c in inv.cobs() if ini <= c <= fin]
    e = estilos()
    wb = libro()
    ws = wb.active
    ws.title = "Resumen por fondo"
    ws.append(["Valorizaciones diarias informadas por Banco Santander Chile - %s" % etiqueta])
    ws["A1"].font = e["titulo"]
    ws.append(["MTM neto desde el lado del Fondo de Pensiones (positivo = a favor del fondo). Fuente: reportes "
               "diarios REPORTE MTM FORWARD y SWAP AFP CUPRUM enviados por el banco. Umbral del contrato: US$ %s."
               % "{:,.0f}".format(args.umbral).replace(",", ".")])
    ws.append(["Contratos con garantia: suscritos desde el %s (%s). El umbral se compara con el MTM neto de esos "
               "contratos, sin considerar garantias ya constituidas." % (ftxt(pr.corte), pr.corte_txt)])
    encabezado(ws, ["Fecha de valorizacion (cierre)", "Emitido el", "Fondo", "N contratos", "MTM neto total (CLP)",
                    "MTM neto total (miles CLP)", "N contratos con garantia", "MTM neto con garantia (CLP)",
                    "MTM neto con garantia (miles CLP)", "Dolar del reporte", "MTM neto con garantia (USD)",
                    "Supera umbral", "Lo que correspondia segun el contrato"],
               [16, 12, 7, 10, 20, 18, 12, 20, 18, 11, 16, 10, 62])
    resumen_dia = []
    for cob in cobs:
        fw, sw = inv.banco("FWD", cob), inv.banco("SWAP", cob)
        usd = (fw or sw).usd or (sw or fw).usd
        for f in "ABCDE":
            todos, gar = [], []
            for r in (fw, sw):
                if r is None:
                    continue
                signo = pr.calib.get(r.tipo, (0, -1, ""))[1]
                for op in r.ops:
                    if op["fondo"] == f and op["mtm"] is not None:
                        todos.append(op["mtm"] * signo)
                        if pr.con_garantia_op(op):
                            gar.append(op["mtm"] * signo)
            if not todos:
                continue
            tot, tg = sum(todos), sum(gar)
            usd_v = tg / usd if usd else None
            supera = usd_v is not None and abs(usd_v) > args.umbral
            if usd_v is None:
                txt = "sin dolar en el reporte"
            elif not gar:
                txt = "Sin contratos con garantia"
            elif usd_v > args.umbral:
                txt = "A favor del fondo sobre el umbral: correspondia requerir garantias al banco"
            elif usd_v < -args.umbral:
                txt = "A favor del banco sobre el umbral: correspondia enterar garantias al banco (si las pide)"
            else:
                txt = "Bajo el umbral: sin llamado"
            ws.append([ftxt(cob), ftxt((fw or sw).emision), f, len(todos), redondear(tot), redondear(tot / 1000.0),
                       len(gar), redondear(tg), redondear(tg / 1000.0), usd, redondear(usd_v),
                       "SI" if supera else "no", txt])
            if supera:
                ws.cell(ws.max_row, 12).fill = e["rojo"]
                ws.cell(ws.max_row, 13).fill = e["rojo"]
            resumen_dia.append((cob, f, tg, usd_v))
    formato_numeros(ws, (5, 6, 8, 9, 11), desde=5)
    formato_numeros(ws, (10,), desde=5, decimales=True)
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = "A4:M%d" % ws.max_row

    wd = wb.create_sheet("Detalle por operacion")
    encabezado(wd, ["Fecha de valorizacion (cierre)", "Emitido el", "Reporte", "Fondo", "N operacion",
                    "Tipo operacion", "Fecha trade", "Fecha inicio", "Fecha vencimiento", "Moneda", "Nominal",
                    "Precio ejercicio / tasa", "Moneda activa", "MTM activa", "Moneda pasiva", "MTM pasiva",
                    "MTM neto CLP (informado por el banco)", "MTM neto CLP (lado del fondo)", "Con garantia",
                    "Archivo"],
               [14, 11, 8, 6, 14, 9, 11, 11, 12, 7, 18, 12, 8, 20, 8, 20, 20, 20, 9, 45])
    for cob in cobs:
        for tipo in ("FWD", "SWAP"):
            r = inv.banco(tipo, cob)
            if r is None:
                continue
            s = pr.calib.get(tipo, (0, -1))[1]
            for op in r.ops:
                wd.append([ftxt(cob), ftxt(r.emision), "Forward" if tipo == "FWD" else "Swap", op["fondo"], op["id"],
                           op["tipo_op"], ftxt(op["trade"]), ftxt(op["inicio"]), ftxt(op["venc"]), op["moneda"],
                           op["nominal"], op["strike"] if tipo == "FWD" else op["tasa"], op["mon_act"],
                           op["mtm_act"], op["mon_pas"], op["mtm_pas"], op["mtm"],
                           (op["mtm"] * s) if op["mtm"] is not None else None,
                           "si" if pr.con_garantia_op(op) else "no", r.ruta.name])
    formato_numeros(wd, (11, 14, 16, 17, 18), decimales=True)
    wd.freeze_panes = "A2"
    wd.auto_filter.ref = wd.dimensions

    wdias = wb.create_sheet("Dias del mes")
    encabezado(wdias, ["Dia", "Dia habil", "Reporte forward", "Reporte swap", "Observacion"], [12, 10, 45, 45, 50])
    d = ini
    while d <= fin:
        fw, sw = inv.banco("FWD", d), inv.banco("SWAP", d)
        obs = ""
        if habil(d) and not (fw and sw):
            obs = "Falta el reporte del banco de este cierre (buscarlo en el correo de Santander)"
        elif not habil(d):
            obs = "feriado" if d in FERIADOS_CL else "fin de semana"
        wdias.append([ftxt(d), "si" if habil(d) else "no", fw.ruta.name if fw else "", sw.ruta.name if sw else "", obs])
        if habil(d) and not (fw and sw):
            wdias.cell(wdias.max_row, 5).fill = e["amarillo"]
        d += dt.timedelta(days=1)

    wsp = wb.create_sheet("Comparacion con la SP")
    encabezado(wsp, ["Fecha D-2.16", "Cierre del banco usado", "Fondo", "Contratos con garantia",
                     "SP con garantia (miles CLP)", "Banco x -1 con garantia (miles CLP)",
                     "Contratos", "Suma valorizacion SP (miles CLP)", "Suma banco x -1 (miles CLP)",
                     "Suma valorizacion AFP informada", "Suma valorizacion contraparte informada",
                     "Sin dato del banco"],
               [12, 14, 6, 10, 18, 18, 10, 18, 18, 18, 18, 10])
    for T in sorted(pr.dias):
        if not (ini <= T <= fin + dt.timedelta(days=5)):
            continue
        dia = pr.dias[T]
        acum = collections.defaultdict(lambda: collections.Counter())
        for x in dia["filas"]:
            r = dia["res"][id(x)]
            f = str(x.get("fondo") or "").strip().upper()[-1:]
            c = acum[f]
            c["n"] += 1
            c["sp"] += r["sp"] or 0
            c["banco"] += r["cp_corr"] or 0
            c["afp"] += r["afp_info"] or 0
            c["cp"] += r["cp_info"] or 0
            c["sin"] += 0 if r["cp_corr"] is not None else 1
            if pr.con_garantia_x(x):
                c["gn"] += 1
                c["gsp"] += r["sp"] or 0
                c["gbanco"] += r["cp_corr"] or 0
        for f in sorted(acum):
            c = acum[f]
            wsp.append([ftxt(T), ftxt(dia["cob"]), f, c["gn"], c["gsp"], c["gbanco"], c["n"], c["sp"],
                        c["banco"], c["afp"], c["cp"], c["sin"]])
    formato_numeros(wsp, (5, 6, 8, 9, 10, 11))
    wsp.freeze_panes = "A2"
    wsp.auto_filter.ref = wsp.dimensions
    originales = salida / ("Letra c - Reportes originales del banco %s" % etiqueta)
    for cob in cobs:
        for tipo in ("FWD", "SWAP"):
            r = inv.banco(tipo, cob)
            if r is None:
                continue
            ruta_larga(originales).mkdir(parents=True, exist_ok=True)
            destino = originales / r.ruta.name
            if not ruta_larga(destino).exists():
                shutil.copy2(str(ruta_larga(r.ruta)), str(ruta_larga(destino)))
    nombre = "Letra c - Valorizaciones diarias Banco Santander Chile %s.xlsx" % etiqueta
    return guardar(wb, salida / nombre), len(cobs), sum(1 for x in resumen_dia if x[3] is not None and
                                                        abs(x[3]) > args.umbral)


# ----------------------------------------------------------------------------------------------- 3. Anexo N4
COLS_LEVANTAMIENTO = ["MTM Santander x -1 (miles)", "N operacion Santander", "Pareo Santander"]


def escribir_anexo4(pr, salida):
    """Valorizacion contraparte (letra d): copia del D-2.16 (consolidado o diario) con valorizacion_contraparte de
    las filas de Santander = MTM NETO CLP x -1 / 1000, solo donde estaba vacia o en 0 (salvo --reemplazar), y 3
    columnas a la derecha para el levantamiento. Mas un resumen. -> (ruta resumen, [copias], totales)"""
    e = estilos()
    reemplazar = getattr(pr.args, "reemplazar", False)
    wb = libro()
    ws = wb.active
    ws.title = "Resumen por dia"
    ws.append(["%s - Valorizacion contraparte Banco Santander Chile (D-2.16)" % NUMERO_OFICIO])
    ws["A1"].font = e["titulo"]
    ws.append(["valorizacion_contraparte = MTM NETO CLP del reporte de Santander x -1 (Santander informa desde su "
               "lado) / 1000 (miles de pesos), del reporte que llego ese dia. Solo se llena donde estaba vacia o en 0"
               "%s." % (" (con --reemplazar tambien se pisa lo que tenia otro valor)" if reemplazar else
                        "; lo que ya tenia otro valor no se pisa")])
    ws.append([])
    encabezado(ws, ["Fecha informe", "Contratos Santander", "Reporte usado (cierre)", "Llenados", "Ya tenian el mismo",
                    "Ya tenian otro valor", "Sin pareja", "Operaciones del banco", "Banco no usado",
                    "Suma SP pareados (miles)", "Suma contraparte Santander (miles)", "Diferencia mediana vs SP",
                    "Lejos de la SP", "Como se eligio el reporte"],
               [12, 10, 14, 9, 9, 9, 9, 10, 9, 18, 18, 12, 9, 70])
    wf = wb.create_sheet("Por fondo y dia")
    encabezado(wf, ["Fecha informe", "Fondo", "Contratos Santander", "Con MTM", "Suma SP (miles)", "Suma AFP (miles)",
                    "Suma contraparte Santander (miles)", "Suma del reporte completo x -1 (miles)",
                    "Contraparte - SP (miles)"], [12, 6, 10, 9, 18, 18, 18, 18, 16])
    wr = wb.create_sheet("Revisar")
    encabezado(wr, ["Fecha informe", "Fondo", "archivo_xml", "Hoja", "Linea", "Instrumento", "Serie", "Precio",
                    "Suscripcion", "Unidades", "Valorizacion SP", "Valorizacion AFP", "Contraparte informada",
                    "Contraparte Santander", "Contraparte / SP", "N operacion Santander", "Resultado", "Fila"],
               [12, 6, 26, 6, 6, 10, 26, 11, 11, 16, 14, 14, 14, 14, 10, 14, 60, 8])
    wl = wb.create_sheet("Santander no usado")
    encabezado(wl, ["Fecha informe", "Cierre", "Fondo", "Tipo", "N operacion", "Tipo operacion", "Moneda", "Nominal",
                    "Inicio", "Vencimiento", "Precio / tasa", "MTM NETO CLP (banco)", "x -1 (miles)", "Reporte"],
               [12, 11, 6, 6, 14, 9, 7, 16, 11, 11, 11, 17, 14, 44])
    copias = collections.defaultdict(dict)       # D216 -> {(fila, col): cambio}
    columnas = {}                                # D216 -> columna donde empiezan las 3 del levantamiento
    escritas = collections.defaultdict(list)     # D216 -> [(x, valor escrito en contraparte o None, mtm)]
    total = collections.Counter()
    for T in sorted(pr.dias):
        dia = pr.dias[T]
        d = dia["d216"]
        if d not in columnas:
            m = {}
            if d.fila_enc:
                # si la copia ya trae las columnas del levantamiento (se volvio a correr sobre ella), se reutilizan
                enc = leer_encabezado(d)
                m = {clave(v): j + 1 for j, v in enumerate(enc) if v is not None}
            c0 = m.get(clave(COLS_LEVANTAMIENTO[0]))
            columnas[d] = c0 or d.ultima_col + 1
            if not c0:
                for k, nombre in enumerate(COLS_LEVANTAMIENTO):
                    copias[d][(d.fila_enc, columnas[d] + k)] = (nombre, True, d.col["cp"] + 1)
        c0 = columnas[d]
        n = collections.Counter()
        err = []
        for x in dia["filas"]:
            r = dia["res"][id(x)]
            sp, info, nuevo = r["sp"], r["cp_info"], r["cp_corr"]
            op = r.get("op")
            escrito = None
            if nuevo is None:
                n["sin"] += 1
                estado = "sin pareja: %s" % r["cp_nota"]
            elif not info:
                n["llenado"] += 1
                escrito = nuevo
                estado = "llenado"
            elif abs(info - nuevo) <= 1:
                n["mismo"] += 1
                estado = "ya tenia el mismo valor"
            elif reemplazar:
                n["otro"] += 1
                escrito = nuevo
                estado = "reemplazado (antes %s)" % "{:,.0f}".format(info)
            else:
                n["otro"] += 1
                estado = "ya tenia otro valor (%s): no se piso" % "{:,.0f}".format(info)
            lejos = ""
            if nuevo is not None and sp and abs(sp) >= 1000:
                ratio = nuevo / sp
                err.append(abs(math.log10(abs(nuevo) / abs(sp))) if nuevo * sp > 0 else 1.0)
                # solo montos que importan: signo distinto con ambos >= 1 millon de pesos; o mas del doble / menos de la
                # mitad con la SP >= 10 millones (los forwards chicos cambian mucho con el dolar de un dia a otro)
                if ratio < 0 and abs(nuevo) >= 1000:
                    lejos = "signo distinto a la SP"
                elif ratio > 0 and abs(sp) >= 10000 and not 0.5 <= ratio <= 2:
                    lejos = "lejos de la SP (x%.2f)" % ratio
                if lejos:
                    n["lejos"] += 1
                    estado += " | revisar: " + lejos
            if escrito is not None:
                copias[d][(x["fila"], d.col["cp"] + 1)] = (escrito, texto_numerico(x.get("cp")))
            if nuevo is not None:
                copias[d][(x["fila"], c0)] = (nuevo, False, d.col["cp"] + 1)
                copias[d][(x["fila"], c0 + 1)] = (op["id"], True)
            copias[d][(x["fila"], c0 + 2)] = (estado, True)
            escritas[d].append((x, escrito, nuevo))
            if not estado.startswith(("llenado", "ya tenia el mismo")) or lejos:
                wr.append([T, x.get("fondo"), x.get("archivo"), x.get("hoja"), x.get("linea"), x.get("instrumento"),
                           x.get("serie"), num(x.get("precio")), fecha(x.get("suscripcion")), num(x.get("unidades")),
                           sp, r["afp_info"], info, nuevo, (nuevo / sp) if (nuevo is not None and sp) else None,
                           op["id"] if op else None, estado, x["fila"]])
                wr.cell(wr.max_row, 17).fill = e["rojo"] if nuevo is None else e["amarillo"]
        for op in dia["libres"]:
            wl.append([T, op["reporte"].cob, op["fondo"], op["reporte"].tipo, op["id"], op["tipo_op"], op["moneda"],
                       op["nominal"], op["inicio"], op["venc"],
                       op["strike"] if op["reporte"].tipo == "FWD" else op["tasa"], op["mtm"],
                       redondear(pr.valor_banco(op)), op["reporte"].ruta.name])
        pareados = [(x, dia["res"][id(x)]) for x in dia["filas"] if dia["res"][id(x)]["cp_corr"] is not None]
        ws.append([T, len(dia["filas"]), ftxt(dia["cob"]), n["llenado"], n["mismo"], n["otro"], n["sin"],
                   len(dia["filas"]) - n["sin"] + len(dia["libres"]), len(dia["libres"]),
                   sum(r["sp"] or 0 for x, r in pareados), sum(r["cp_corr"] for x, r in pareados),
                   ("%.1f%%" % ((10 ** mediana(err) - 1) * 100)) if err else "-", n["lejos"], dia["nota_cob"]])
        if n["sin"] or n["otro"] or dia["libres"] or n["lejos"]:
            ws.cell(ws.max_row, 7).fill = e["amarillo"]
        for fondo in "ABCDE":
            del_fondo = [x for x in dia["filas"] if str(x.get("fondo") or "").strip().upper()[-1:] == fondo]
            ops_f = [op for op in pr.inv.ops_de(dia["cob"]) if op["fondo"] == fondo] if dia["cob"] else []
            if not del_fondo and not ops_f:
                continue
            res_f = [dia["res"][id(x)] for x in del_fondo]
            spf = sum(r["sp"] or 0 for r in res_f)
            cpf = sum(r["cp_corr"] or 0 for r in res_f)
            wf.append([T, fondo, len(del_fondo), sum(1 for r in res_f if r["cp_corr"] is not None), spf,
                       sum(r["afp_info"] or 0 for r in res_f), cpf,
                       sum(redondear(pr.valor_banco(op)) or 0 for op in ops_f), cpf - spf])
        total.update(n)
    for hoja, cols_fecha in ((ws, [1]), (wf, [1]), (wr, [1, 9]), (wl, [1, 2, 9, 10])):
        for fila in hoja.iter_rows(min_row=2 if hoja is not ws else 5):
            for j in cols_fecha:
                if j - 1 < len(fila) and isinstance(fila[j - 1].value, (dt.date, dt.datetime)):
                    fila[j - 1].number_format = "dd-mm-yyyy"
        hoja.freeze_panes = "A2" if hoja is not ws else "A5"
    formato_numeros(ws, (10, 11), desde=5)
    formato_numeros(wf, (5, 6, 7, 8, 9))
    formato_numeros(wr, (10, 11, 12, 13, 14))
    formato_numeros(wl, (8, 12, 13))
    for fila in wr.iter_rows(min_row=2):
        fila[14].number_format = "0.00"
    for hoja in (wf, wr, wl):
        hoja.auto_filter.ref = hoja.dimensions
    ruta = guardar(wb, salida / "Valorizacion contraparte Santander - resumen.xlsx")

    hechos = []
    for d, cambios in copias.items():
        destino = salida / ("%s (valorizacion contraparte Santander)%s" % (d.ruta.stem, d.ruta.suffix))
        if d.ruta.suffix.lower() == ".csv":
            pr.avisos.append("%s es CSV: no se genera la copia (usar el resumen)" % d.ruta.name)
            continue
        try:
            decir("  Escribiendo la copia de %s (%d celdas)..." % (d.ruta.name, len(cambios)))
            parchar_xlsx(d.ruta, destino, cambios)
        except PermissionError:
            pr.avisos.append("No pude escribir %s (abierto en Excel?)" % destino.name)
            continue
        # verificacion: cada valor quedo en la fila de su serie
        decir("  Verificando la copia...")
        leidas = leer_filas(destino)
        js, jc = d.col["serie"], d.col["cp"]
        malas = 0
        for x, escrito, nuevo in escritas[d]:
            fila = leidas[x["fila"] - 1] if x["fila"] - 1 < len(leidas) else []
            serie = str(fila[js] if js < len(fila) else "").strip()
            v = num(fila[jc]) if jc < len(fila) else None
            v0 = num(fila[columnas[d] - 1]) if columnas[d] - 1 < len(fila) else None
            if serie != str(x.get("serie") or "").strip() or \
                    (escrito is not None and (v is None or abs(v - escrito) > 0.5)) or \
                    (nuevo is not None and (v0 is None or abs(v0 - nuevo) > 0.5)):
                malas += 1
        if malas:
            mala = destino.with_name(destino.stem + " (NO USAR - revisar)" + destino.suffix)
            os.replace(str(ruta_larga(destino)), str(ruta_larga(mala)))
            pr.avisos.append("%s: la verificacion no calzo en %d filas; quedo como '%s', no lo uses" % (
                d.ruta.name, malas, mala.name))
            decir("  ATENCION: la verificacion no calzo en %d filas: no uses %s" % (malas, mala.name))
            continue
        hechos.append(destino)
    return ruta, hechos, total


def leer_encabezado(d):
    try:
        return leer_filas(d.ruta, max_filas=d.fila_enc)[d.fila_enc - 1]
    except Exception:
        return []


def texto_numerico(v):
    return isinstance(v, str) and num(v) is not None and bool(re.search(r"\d", v))


def _letras(col):
    s = ""
    while col:
        col, r = divmod(col - 1, 26)
        s = chr(65 + r) + s
    return s


def _indice_col(ref):
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group(0):
        n = n * 26 + ord(ch) - 64
    return n


def parchar_xlsx(origen, destino, cambios):
    """Copia exacta del xlsx cambiando solo esas celdas de la primera hoja (estilos, filtros y todo lo demas queda
    igual). cambios: {(fila, col): (valor, es_texto)} o (valor, es_texto, col_estilo): una celda nueva toma el formato
    de la celda de esa columna en la misma fila."""
    import zipfile
    import xml.etree.ElementTree as ET
    from xml.sax.saxutils import escape
    if not cambios:
        shutil.copy2(str(ruta_larga(origen)), str(ruta_larga(destino)))
        return
    with zipfile.ZipFile(str(ruta_larga(origen))) as z:
        infos = z.infolist()
        datos = {i.filename: z.read(i.filename) for i in infos}
    ns_main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    ns_rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    wbx = ET.fromstring(datos["xl/workbook.xml"])
    rid = wbx.find(ns_main + "sheets").find(ns_main + "sheet").get(ns_rel + "id")
    rels = ET.fromstring(datos["xl/_rels/workbook.xml.rels"])
    destino_hoja = [r.get("Target") for r in rels if r.get("Id") == rid][0]
    hoja = destino_hoja.lstrip("/") if destino_hoja.startswith("/") else "xl/" + destino_hoja
    xml = datos[hoja].decode("utf-8")
    sst = datos.get("xl/sharedStrings.xml")
    sst = sst.decode("utf-8") if sst is not None else None
    nuevos_textos = []
    idx_textos = {}
    base_idx = 0
    if sst is not None:
        m = re.search(r'uniqueCount="(\d+)"', sst)
        base_idx = int(m.group(1)) if m else len(re.findall(r"<si[ >]", sst))
    ultima = max(f for f, c in cambios)
    inicios = {}
    fin_datos = xml.find("</sheetData>")
    siguiente = None
    for m in re.finditer(r'<row\b[^>]*?\br="(\d+)"', xml):
        n = int(m.group(1))
        if n > ultima:
            siguiente = m.start()
            break
        inicios[n] = m.start()
    orden = sorted(inicios)
    fin_fila = {}
    for k, n in enumerate(orden):
        fin_fila[n] = inicios[orden[k + 1]] if k + 1 < len(orden) else (siguiente if siguiente is not None
                                                                         else fin_datos)
    reemplazos = []
    col_max = 0
    for (fila, col), cambio in sorted(cambios.items()):
        valor, texto = cambio[0], cambio[1]
        col_estilo = cambio[2] if len(cambio) > 2 else None
        col_max = max(col_max, col)
        if fila not in inicios:
            raise ValueError("no encuentro la fila %d en el XML" % fila)
        a, b = inicios[fila], fin_fila[fila]
        trozo = xml[a:b]
        ref = "%s%d" % (_letras(col), fila)
        mc = re.search(r'<c\b([^>]*?)\br="%s"([^>]*?)(?:/>|>.*?</c>)' % ref, trozo, re.S)
        attrs = (mc.group(1) + mc.group(2)) if mc else ""
        if not mc and col_estilo:
            me = re.search(r'<c\b([^>]*?)\br="%s%d"([^>]*?)(?:/>|>)' % (_letras(col_estilo), fila), trozo)
            attrs = (me.group(1) + me.group(2)) if me else ""
        ms = re.search(r'\bs="(\d+)"', attrs)
        estilo = ' s="%s"' % ms.group(1) if ms else ""
        if texto and sst is not None:
            t = str(valor)
            if t not in idx_textos:
                idx_textos[t] = base_idx + len(nuevos_textos)
                nuevos_textos.append(t)
            nuevo = '<c r="%s"%s t="s"><v>%d</v></c>' % (ref, estilo, idx_textos[t])
        elif texto:
            nuevo = '<c r="%s"%s t="inlineStr"><is><t>%s</t></is></c>' % (ref, estilo, escape(str(valor)))
        else:
            nuevo = '<c r="%s"%s><v>%s</v></c>' % (ref, estilo, valor)
        if mc:
            reemplazos.append((a + mc.start(), a + mc.end(), col, nuevo))
            continue
        if re.match(r"<row\b[^>]*/>", trozo):
            raise ValueError("fila %d vacia" % fila)
        pos = None
        for c in re.finditer(r'<c\b[^>]*?\br="([A-Z]+)\d+"', trozo):
            if _indice_col(c.group(1)) > col:
                pos = c.start()
                break
        if pos is None:
            pos = trozo.rfind("</row>")
        reemplazos.append((a + pos, a + pos, col, nuevo))
    partes, previo = [], 0
    for a, b, _, nuevo in sorted(reemplazos, key=lambda r: (r[0], r[1], r[2])):
        partes.append(xml[previo:a])
        partes.append(nuevo)
        previo = b
    partes.append(xml[previo:])
    xml = "".join(partes)
    md = re.search(r'<dimension ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"', xml)
    if md and md.group(3) and col_max > _indice_col(md.group(3)):
        # columnas nuevas a la derecha: se amplia el rango de la hoja y se quita la pista "spans" de las filas
        xml = xml[:md.start()] + '<dimension ref="%s%s:%s%s"' % (md.group(1), md.group(2), _letras(col_max),
                                                                 md.group(4)) + xml[md.end():]
        xml = re.sub(r'(<row\b[^>]*?)\s+spans="[^"]*"', r"\1", xml)
    datos[hoja] = xml.encode("utf-8")
    if nuevos_textos:
        extra = "".join('<si><t>%s</t></si>' % escape(t) for t in nuevos_textos)
        sst = sst.replace("</sst>", extra + "</sst>")
        sst = re.sub(r'uniqueCount="\d+"', 'uniqueCount="%d"' % (base_idx + len(nuevos_textos)), sst, 1)
        m = re.search(r'\bcount="(\d+)"', sst)
        if m:
            sst = sst[:m.start()] + 'count="%d"' % (int(m.group(1)) + len(nuevos_textos)) + sst[m.end():]
        datos["xl/sharedStrings.xml"] = sst.encode("utf-8")
    temporal = Path(str(destino) + ".tmp")
    try:
        with zipfile.ZipFile(str(ruta_larga(temporal)), "w") as z:
            for info in infos:
                z.writestr(info, datos[info.filename], compress_type=info.compress_type)
        os.replace(str(ruta_larga(temporal)), str(ruta_larga(destino)))
    finally:
        if ruta_larga(temporal).exists():
            ruta_larga(temporal).unlink()


# ----------------------------------------------------------------------------------------------- 4. conciliacion
def escribir_conciliacion(pr, salida):
    e = estilos()
    wb = libro()
    ws = wb.active
    ws.title = "Resumen"
    ws.append(["Conciliacion diaria D-2.16 vs reportes de Banco Santander Chile"])
    ws["A1"].font = e["titulo"]
    ws.append([])
    encabezado(ws, ["Fecha D-2.16", "Cierre del banco", "Contratos D-2.16", "Pareados", "D-2.16 sin el banco",
                    "de ellos nuevos o vencidos", "Banco sin D-2.16"], [12, 12, 12, 10, 14, 14, 14])
    wd = wb.create_sheet("Sin pareja")
    encabezado(wd, ["Fecha D-2.16", "Cierre del banco", "Lado", "Fondo", "Identificador", "Serie / tipo",
                    "Suscripcion / inicio", "Vencimiento", "Nominal", "Precio / tasa", "Valorizacion",
                    "Observacion"], [12, 12, 22, 6, 16, 32, 12, 12, 18, 12, 16, 60])
    for T in sorted(pr.dias):
        dia = pr.dias[T]
        cob = dia["cob"]
        nuevos = 0
        for x in dia["sin_x"]:
            sus = fecha(x.get("suscripcion"))
            dx = datos_serie(x)
            nuevo = bool(cob and ((sus and sus >= cob) or (dx["venc"] and dx["venc"] <= cob)))
            nuevos += nuevo
            wd.append([ftxt(T), ftxt(cob), "En D-2.16, no en el banco", str(x.get("fondo") or "")[-1:],
                       "VM_TRAN_DEAL %s" % x.get("deal"), x.get("serie"), ftxt(sus), ftxt(dx["venc"]),
                       num(x.get("unidades")), num(x.get("precio")) if dx["tipo"] == "FWD" else dx["tasa"],
                       num(x.get("sp")), dia["res"][id(x)]["cp_nota"]])
            if not nuevo:
                wd.cell(wd.max_row, 12).fill = e["rojo"]
        libres = [op for op in dia["libres"] if not (op["venc"] and op["venc"] <= T)]
        for op in libres:
            wd.append([ftxt(T), ftxt(cob), "En el banco, no en D-2.16", op["fondo"], "N %s" % op["id"],
                       "%s %s" % (op["reporte"].tipo, op["tipo_op"] or ""), ftxt(op["trade"] or op["inicio"]),
                       ftxt(op["venc"]), op["nominal"], op["strike"] if op["reporte"].tipo == "FWD" else op["tasa"],
                       pr.valor_banco(op), "el banco la informa y no esta en el D-2.16 de Santander"])
            wd.cell(wd.max_row, 12).fill = e["amarillo"]
        ws.append([ftxt(T), ftxt(cob), len(dia["filas"]), len(dia["filas"]) - len(dia["sin_x"]), len(dia["sin_x"]),
                   nuevos, len(libres)])
    formato_numeros(wd, (9, 11))
    wd.freeze_panes = "A2"
    wd.auto_filter.ref = wd.dimensions

    fecha_op, fondo_op = pr.args.operacion
    wo = wb.create_sheet("Operacion consultada")
    wo.append(["Contratos del Fondo %s suscritos el %s (letra a del oficio): estado dia a dia" % (
        fondo_op, ftxt(fecha_op))])
    wo["A1"].font = e["titulo"]
    wo.append([])
    encabezado(wo, ["Fecha D-2.16", "Cierre del banco", "VM_TRAN_DEAL", "SER_SERIE", "Nominal", "Precio / tasa",
                    "VALORIZACION_SP", "En el reporte del banco", "N operacion del banco", "MTM banco (lado fondo)",
                    "Observacion"], [12, 12, 12, 30, 16, 12, 14, 12, 16, 16, 60])
    vistos = set()
    for T in sorted(pr.dias):
        dia = pr.dias[T]
        for x in dia["filas"]:
            if str(x.get("fondo") or "").strip().upper()[-1:] != fondo_op or fecha(x.get("suscripcion")) != fecha_op:
                continue
            vistos.add(x.get("deal"))
            r = dia["res"][id(x)]
            op = r.get("op")
            dx = datos_serie(x)
            wo.append([ftxt(T), ftxt(dia["cob"]), x.get("deal"), x.get("serie"), num(x.get("unidades")),
                       num(x.get("precio")) if dx["tipo"] == "FWD" else dx["tasa"], r["sp"], "SI" if op else "NO",
                       op["id"] if op else "", r["cp_corr"], r["cp_nota"]])
            if not op:
                wo.cell(wo.max_row, 8).fill = e["rojo"]
    # operaciones del banco con esa fecha que no estan en el D-2.16 (por si el banco la tiene con otros datos)
    for cob in pr.inv.cobs():
        for op in pr.inv.ops_de(cob):
            if op["fondo"] == fondo_op and fecha_op in (op["trade"], op["inicio"]):
                usada = any(r.get("op") is op for d in pr.dias.values() for r in d["res"].values())
                if not usada:
                    wo.append(["", ftxt(cob), "", "%s %s" % (op["reporte"].tipo, op["tipo_op"] or ""), op["nominal"],
                               op["strike"] or op["tasa"], None, "SI (sin pareja en D-2.16)", op["id"],
                               pr.valor_banco(op), "esta en el reporte del banco pero no calzo con un contrato del "
                                                   "D-2.16 de esa fecha"])
    if not vistos:
        wo.append(["", "", "", "No hay contratos del Fondo %s suscritos el %s en los D-2.16 encontrados" % (
            fondo_op, ftxt(fecha_op))])
    formato_numeros(wo, (5, 7, 10), desde=4)
    return guardar(wb, salida / "Conciliacion D-2.16 vs Santander.xlsx")


# ----------------------------------------------------------------------------------------------- 5. correos
PALABRAS_LLAMADO = re.compile(r"garant|margin|colateral|collateral|llamad|\bcall\b|liberac|devoluc|restituc|"
                              r"enter[ao]|traspas|devolver|exposure|exposici", re.I)
PALABRAS_MTM = re.compile(r"\bmtm\b|mark.to.market|valoriz", re.I)
PR_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"


def _smtp(direccion):
    try:
        if direccion is None:
            return ""
        if direccion.Type == "EX":
            u = direccion.GetExchangeUser()
            if u is not None:
                return (u.PrimarySmtpAddress or "").lower()
        return (direccion.Address or "").lower()
    except Exception:
        return ""


def _direcciones(it):
    salida = []
    try:
        if it.SenderEmailType == "EX":
            salida.append(_smtp(it.Sender))
        else:
            salida.append((it.SenderEmailAddress or "").lower())
    except Exception:
        pass
    try:
        for r in it.Recipients:
            try:
                a = r.PropertyAccessor.GetProperty(PR_SMTP)
            except Exception:
                a = r.Address
            salida.append((a or "").lower())
    except Exception:
        pass
    return [a for a in salida if a]


def exportar_correos(args, salida):
    try:
        import win32com.client
    except ImportError:
        decir("  No esta pywin32 (win32com): no puedo leer Outlook. En Anaconda: pip install pywin32")
        return None, 0
    desde, hasta = args.correos_desde, args.correos_hasta
    decir("  Buscando correos con %s entre el %s y el %s (solo se copian; nada se mueve ni se borra)..." % (
        "/".join(DOMINIOS_CORREO), ftxt(desde), ftxt(hasta)))
    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    carpetas = []
    omitir = ("eliminad", "deleted", "no deseado", "junk", "borrador", "draft", "calendar", "contact", "tarea",
              "task", "nota", "note", "diario", "journal", "rss", "conflict", "sync", "sincroniz", "outbox",
              "bandeja de salida")

    def recorrer(f, ruta):
        try:
            nombre = f.Name
        except Exception:
            return
        if any(o in nombre.lower() for o in omitir):
            return
        try:
            if f.DefaultItemType == 0:
                carpetas.append((f, ruta + "/" + nombre))
            for sub in f.Folders:
                recorrer(sub, ruta + "/" + nombre)
        except Exception:
            pass

    for store in ns.Stores:
        try:
            raiz = store.GetRootFolder()
        except Exception:
            continue
        for f in raiz.Folders:
            recorrer(f, store.DisplayName)
    base = salida / "Letra b - Correos"
    filas, ids = [], set()
    limite_alto = dt.datetime.combine(hasta, dt.time(23, 59, 59))
    limite_bajo = dt.datetime.combine(desde, dt.time(0, 0))
    for f, ruta in carpetas:
        try:
            items = f.Items
            items.Sort("[ReceivedTime]", True)
        except Exception:
            continue
        for it in items:
            try:
                if it.Class != 43:
                    continue
                t = it.ReceivedTime
                t = dt.datetime(t.year, t.month, t.day, t.hour, t.minute, t.second)
            except Exception:
                continue
            if t > limite_alto:
                continue
            if t < limite_bajo:
                break
            dirs = _direcciones(it)
            if not any(dom in a for a in dirs for dom in DOMINIOS_CORREO):
                continue
            try:
                eid = it.EntryID
            except Exception:
                eid = None
            if eid in ids:
                continue
            ids.add(eid)
            asunto = it.Subject or ""
            try:
                cuerpo = (it.Body or "")[:6000]
            except Exception:
                cuerpo = ""
            if PALABRAS_LLAMADO.search(asunto) or PALABRAS_LLAMADO.search(cuerpo[:3000]):
                cat = "Llamados"
            elif PALABRAS_MTM.search(asunto):
                cat = "Reportes MTM"
            else:
                cat = "Otros"
            carpeta = base / cat
            ruta_larga(carpeta).mkdir(parents=True, exist_ok=True)
            nombre = "%s %s.msg" % (t.strftime("%Y-%m-%d %H%M"), limpiar_nombre(asunto, 40))
            destino = carpeta / nombre
            k = 2
            while ruta_larga(destino).exists():
                destino = carpeta / ("%s (%d).msg" % (nombre[:-4], k))
                k += 1
            guardado = destino.name
            try:
                if len(str(destino)) < 250:
                    it.SaveAs(str(destino), 9)
                else:
                    raise OSError("ruta larga")
            except Exception:
                try:
                    import tempfile
                    tmp = Path(tempfile.gettempdir()) / ("oficio_%d.msg" % len(filas))
                    it.SaveAs(str(tmp), 9)
                    shutil.move(str(tmp), str(ruta_larga(destino)))
                except Exception as ex:
                    guardado = "NO SE PUDO GUARDAR: %s" % ex
            try:
                adj = "; ".join(it.Attachments.Item(i + 1).FileName for i in range(it.Attachments.Count))
            except Exception:
                adj = ""
            try:
                de = it.SenderName
            except Exception:
                de = ""
            try:
                para, cc = it.To, it.CC
            except Exception:
                para = cc = ""
            filas.append([t, ruta, cat, de, para, cc, asunto, adj, guardado])
    filas.sort(key=lambda r: r[0])
    e = estilos()
    wb = libro()
    ws = wb.active
    ws.title = "Correos"
    encabezado(ws, ["Fecha", "Carpeta de Outlook", "Categoria", "De", "Para", "CC", "Asunto", "Adjuntos",
                    "Archivo .msg"], [17, 30, 18, 25, 40, 30, 60, 50, 60])
    for r in filas:
        ws.append(r)
        ws.cell(ws.max_row, 1).number_format = "dd-mm-yyyy hh:mm"
        if r[2] == "Llamados":
            ws.cell(ws.max_row, 3).fill = e["verde"]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ruta_larga(base).mkdir(parents=True, exist_ok=True)
    ruta = guardar(wb, base / "Indice de correos.xlsx")
    return ruta, len(filas)


# ----------------------------------------------------------------------------------------------- principal
def leer_fecha_arg(texto):
    f = fecha(texto)
    if f is None:
        raise argparse.ArgumentTypeError("fecha no valida: %s (usa dd-mm-aaaa)" % texto)
    return f


def leer_mes(texto):
    m = re.match(r"^(\d{4})-(\d{1,2})$", str(texto).strip()) or re.match(r"^(\d{1,2})-(\d{4})$", str(texto).strip())
    if not m:
        raise argparse.ArgumentTypeError("mes no valido: %s (usa aaaa-mm)" % texto)
    a, b = m.groups()
    return (int(a), int(b)) if len(a) == 4 else (int(b), int(a))


def leer_operacion(texto):
    partes = str(texto).split(":")
    f = fecha(partes[0])
    if f is None:
        raise argparse.ArgumentTypeError("usa dd-mm-aaaa:FONDO, ej. 22-10-2026:C")
    return f, (partes[1].strip().upper()[-1:] if len(partes) > 1 else "C")


def preguntar(texto, defecto=""):
    try:
        r = input(texto).strip()
    except (EOFError, KeyboardInterrupt):
        return defecto
    return r or defecto


def mantener_encendido(activar):
    """Windows: mientras corre la script el PC no se suspende por inactividad (la pantalla si se puede apagar).
    No evita un apagado manual, uno de Windows Update ni cerrar la tapa del notebook."""
    if os.name != "nt":
        return False
    try:
        import ctypes
        es_continuo, es_sistema = 0x80000000, 0x00000001
        return bool(ctypes.windll.kernel32.SetThreadExecutionState(es_continuo | (es_sistema if activar else 0)))
    except Exception:
        return False


def fin_de_mes(a, m):
    return dt.date(a + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)


def nombre_mes(a, m):
    return "%s %d" % ([k for k, v in MESES.items() if v == m and k != "setiembre"][0], a)


class Plan:
    """Que fechas se procesan en una corrida."""

    def __init__(self, desde, hasta, n3_ini, n3_fin, n3_etiqueta, prueba):
        self.desde, self.hasta = desde, hasta
        self.n3_ini, self.n3_fin, self.n3_etiqueta = n3_ini, n3_fin, n3_etiqueta
        self.prueba = prueba
        self.con_anexo3 = False

    def texto(self):
        return "D-2.16 del %s al %s%s" % (ftxt(self.desde), ftxt(self.hasta), (
            "; valorizaciones del banco %s" % self.n3_etiqueta) if self.con_anexo3 else "")


def plan_todas(args, inv):
    fechas = inv.fechas("d216")
    a, m = args.mes_anexo3
    hasta = args.hasta or (fechas[-1] if fechas else dt.date.today())
    return Plan(args.desde or DESDE, hasta, dt.date(a, m, 1), fin_de_mes(a, m), nombre_mes(a, m), False)


def plan_rango(desde, hasta):
    ini = desde - dt.timedelta(days=7)
    etiqueta = ("del %s" % ftxt(desde)) if desde == hasta else ("del %s al %s" % (ftxt(desde), ftxt(hasta)))
    return Plan(desde, hasta, ini, hasta, etiqueta, True)


def leer_rango(texto):
    """'' -> None (todas); '15-10-2026' -> (d, d); '15-10-2026 a 20-10-2026' -> (d1, d2). Error -> ValueError."""
    t = str(texto or "").strip().lower()
    if t in ("", "t", "todas", "todo"):
        return None
    partes = [x for x in re.split(r"\s+(?:a|al|hasta|-)\s+|\s*;\s*|\s+", t) if x]
    fechas = [fecha(x) for x in partes]
    if not fechas or any(f is None for f in fechas) or len(fechas) > 2:
        raise ValueError(texto)
    return (min(fechas), max(fechas))


def ejecutar(args, inv, plan, salida, hace, correos):
    """Una corrida completa para un plan de fechas. Devuelve (codigo, Proceso)."""
    decir("")
    decir("#" * 78)
    decir("# %s%s" % ("PRUEBA: " if plan.prueba else "", plan.texto()))
    decir("#" * 78)
    t0 = dt.datetime.now()
    decir("Leyendo los archivos de esas fechas...")
    if hace("anexo3"):
        rango_cob = (min(plan.desde, plan.n3_ini) - dt.timedelta(days=10), max(plan.hasta, plan.n3_fin))
    else:
        rango_cob = (plan.desde - dt.timedelta(days=10), plan.hasta)
    avisos = inv.cargar((plan.desde, plan.hasta), rango_cob)
    for a_ in avisos:
        decir("  Aviso: " + a_)
    if not inv.bancos:
        decir("No encontre reportes de Santander de esas fechas (REPORTE MTM FORWARD / SWAP AFP CUPRUM).")
        return 1, None
    try:
        ruta_larga(salida).mkdir(parents=True, exist_ok=True)
    except OSError as ex:
        decir("No pude crear %s: %s" % (salida, ex))
        return 1, None
    pr = Proceso(args, inv)
    pr.corte_garantias()
    if hace("anexo3"):
        decir("Contratos con garantia (umbral): suscritos desde el %s (%s)" % (ftxt(pr.corte), pr.corte_txt))
    decir("")
    if inv.d216_por_fecha:
        decir("D-2.16 del %s al %s (reporte de Santander de la carpeta de cada dia):" % (ftxt(plan.desde),
                                                                                       ftxt(plan.hasta)))
        pr.procesar_dias(plan.desde, plan.hasta)
        if not pr.dias:
            decir("    (no hay D-2.16 con contratos de Santander en esas fechas)")
        decir("")
        decir("Control del signo y la unidad contra valorizacion_superintendencia:")
        pr.calibrar_todo()
    try:
        if hace("anexo3"):
            decir("")
            decir("Letra c: valorizaciones diarias del banco %s" % plan.n3_etiqueta)
            ruta, n_cob, n_umbral = escribir_anexo3(pr, salida, plan.n3_ini, plan.n3_fin, plan.n3_etiqueta)
            decir("  %d dias de valorizacion; %d fondo-dia sobre el umbral de US$ %s -> %s" % (
                n_cob, n_umbral, "{:,.0f}".format(args.umbral), ruta.name))
        if hace("anexo4") and pr.dias:
            decir("")
            decir("Valorizacion contraparte (letra d): copia del D-2.16 con el MTM de Santander x -1 / 1000")
            ruta, copias, total = escribir_anexo4(pr, salida)
            decir("  llenados %d | ya tenian el mismo %d | ya tenian otro valor %d%s | sin pareja %d | lejos de la SP %d"
                  % (total["llenado"], total["mismo"], total["otro"],
                     " (reemplazados)" if getattr(args, "reemplazar", False) else " (no se pisaron)", total["sin"],
                     total["lejos"]))
            for c in copias:
                decir("  -> %s" % c.name)
            decir("  -> %s" % ruta.name)
        if hace("conciliacion") and pr.dias:
            decir("")
            decir("Conciliacion y operacion consultada (Fondo %s, %s)" % (args.operacion[1], ftxt(args.operacion[0])))
            ruta = escribir_conciliacion(pr, salida)
            decir("  -> %s" % ruta.name)
        if correos:
            decir("")
            decir("Letra b: correos con Santander")
            args.correos_desde = args.correos_desde_fijo or (plan.n3_ini if hace("anexo3") else plan.desde)
            args.correos_hasta = args.correos_hasta_fijo or (plan.n3_fin if hace("anexo3") else plan.hasta)
            ruta, n = exportar_correos(args, salida)
            if ruta:
                decir("  %d correos copiados -> %s" % (n, ruta.parent.name))
    except Exception as ex:
        decir("")
        decir("ERROR: %s" % ex)
        decir(traceback.format_exc())
    escribir_control(pr, salida, plan.desde, plan.hasta, avisos, plan.n3_ini if hace("anexo3") else None)
    minutos = (dt.datetime.now() - t0).total_seconds() / 60.0
    decir("")
    decir("Listo en %.1f minutos. Resultados en: %s" % (minutos, salida))
    if pr.avisos:
        decir("Revisa la hoja Avisos de 'Control del proceso.xlsx' (%d avisos)." % len(pr.avisos))
    try:
        (ruta_larga(salida) / ("log_%s.txt" % dt.datetime.now().strftime("%Y%m%d_%H%M%S"))).write_text(
            "\n".join(LOG) + "\n", encoding="utf-8")
    except OSError:
        pass
    return 0, pr


def main(argv=None):
    p = argparse.ArgumentParser(description="Oficio %s - Banco Santander Chile" % NUMERO_OFICIO)
    p.add_argument("--buscar-en", action="append", default=None,
                   help="carpeta donde estan los reportes, los ID de Vmetrix y los D-2.16 (se puede repetir)")
    p.add_argument("--salida", help="carpeta donde dejar los resultados (por defecto D2.16\\Oficio)")
    p.add_argument("--todas", action="store_true", help="todas las fechas, sin preguntar (para dejarla corriendo)")
    p.add_argument("--desde", type=leer_fecha_arg, help="primer D-2.16 a corregir (dd-mm-aaaa)")
    p.add_argument("--hasta", type=leer_fecha_arg, help="ultimo D-2.16 a corregir (por defecto el ultimo que haya)")
    p.add_argument("--mes-anexo3", type=leer_mes, default=MES_ANEXO3, help="mes de las valorizaciones (aaaa-mm)")
    p.add_argument("--cierre", choices=["carpeta", "auto", "anterior", "mismo"], default="carpeta",
                   help="reporte del banco para cada fecha_informe: el de la carpeta de ese dia (como el Informe "
                        "Diario, por defecto), el que mejor calza con la SP, el del dia habil anterior o el del mismo "
                        "dia")
    p.add_argument("--consolidado", action="append", default=None,
                   help="ruta del D-2.16 consolidado (copia local); si no se indica, se pregunta")
    p.add_argument("--santander", help="carpeta de Santander con una carpeta por fecha; si no se indica, se pregunta")
    p.add_argument("--reemplazar", action="store_true",
                   help="pisa tambien valorizacion_contraparte que ya tenia un valor distinto de 0")
    p.add_argument("--umbral", type=float, default=UMBRAL_USD, help="umbral del contrato en USD")
    p.add_argument("--desde-garantias", type=leer_fecha_arg, default=DESDE_GARANTIAS,
                   help="contratos con garantia = suscritos desde esta fecha (por defecto se deduce del D-2.16)")
    p.add_argument("--operacion", type=leer_operacion, default=OPERACION_CONSULTADA,
                   help="operacion consultada (letra a): dd-mm-aaaa:FONDO")
    p.add_argument("--anexo3", action="store_true", help="ademas la letra c: valorizaciones diarias del mes y umbral")
    p.add_argument("--conciliacion", action="store_true", help="ademas la letra a: conciliacion y operacion consultada")
    p.add_argument("--correos", action="store_true", help="ademas la letra b: copia los correos de Outlook")
    p.add_argument("--sin-correos", action="store_true", help=argparse.SUPPRESS)
    p.add_argument("--correos-desde", type=leer_fecha_arg)
    p.add_argument("--correos-hasta", type=leer_fecha_arg)
    p.add_argument("--solo", choices=["inventario", "anexo3", "anexo4", "conciliacion", "correos"],
                   action="append")
    p.add_argument("--todas-las-carpetas", action="store_true",
                   help="busca en las 4 carpetas del oficio (BackOffice y D2.16), no solo en la de testeo")
    p.add_argument("--revisar-todo", action="store_true",
                   help="vuelve a abrir todos los archivos (ignora lo recordado de corridas anteriores)")
    p.add_argument("--sin-pausa", action="store_true")
    p.add_argument("--version", action="version", version=VERSION)
    args = p.parse_args(argv)
    args.correos_desde_fijo, args.correos_hasta_fijo = args.correos_desde, args.correos_hasta
    interactivo = sys.stdin is not None and sys.stdin.isatty() and not args.sin_pausa
    solo = set(args.solo or [])
    extras = {"anexo3": args.anexo3, "conciliacion": args.conciliacion}
    hace = lambda parte: (parte in solo) if solo else (parte == "anexo4" or extras.get(parte, False))

    decir("OFICIO %s - BANCO SANTANDER CHILE  (oficio_santander.py v%s)" % (NUMERO_OFICIO, VERSION))
    decir("=" * 78)
    if mantener_encendido(True):
        decir("Mientras corre la script el PC no se suspende (dejalo enchufado y con la tapa abierta).")
    try:
        return _main(args, interactivo, solo, hace)
    finally:
        mantener_encendido(False)


RUTAS_RECORDADAS = Path(__file__).resolve().parent / "oficio_santander_rutas.json"
PATRON_CARPETA_DIA = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def _limpiar_ruta(r):
    """Ruta pegada desde el Explorador ('Copiar como ruta' le pone comillas)."""
    return Path(str(r or "").strip().strip('"').strip("'").strip()) if str(r or "").strip() else None


def leer_rutas():
    try:
        return json.loads(RUTAS_RECORDADAS.read_text(encoding="utf-8"))
    except Exception:
        return {}


def guardar_rutas(santander, consolidado):
    try:
        RUTAS_RECORDADAS.write_text(json.dumps({"santander": str(santander) if santander else "",
                                                "consolidado": str(consolidado) if consolidado else ""},
                                               ensure_ascii=True, indent=1), encoding="utf-8")
    except Exception:
        pass


def carpetas_por_dia(ruta):
    try:
        return sorted(c.name for c in ruta.iterdir() if c.is_dir() and PATRON_CARPETA_DIA.match(c.name))
    except OSError:
        return []


def buscar_consolidado_en(carpeta):
    """En una carpeta: los Excel con 'consolidado' en el nombre (no las copias que deja esta script)."""
    try:
        return sorted((f for f in carpeta.iterdir() if f.is_file() and "consolidado" in f.name.lower() and
                       f.suffix.lower() in (".xlsx", ".xlsm") and not f.name.startswith("~$") and
                       "valorizacion contraparte" not in f.name.lower()),
                      key=lambda f: f.stat().st_mtime, reverse=True)
    except OSError:
        return []


def pedir_rutas(args, interactivo):
    """Ruta de Santander (con una carpeta por dia) y ruta del D-2.16 consolidado. Se preguntan (Enter = la que se
    muestra: la indicada con --santander / --consolidado, la de la vez anterior o la estandar). -> (santander,
    consolidado) o None si no se pudo."""
    antes = leer_rutas()
    def_s = _limpiar_ruta(args.santander) or _limpiar_ruta(antes.get("santander")) or BUSCAR_EN[0]
    def_c = _limpiar_ruta((args.consolidado or [None])[0]) or _limpiar_ruta(antes.get("consolidado"))
    if def_c is None or not def_c.exists():
        encontrados = buscar_consolidado_en(OFICIO_D216) + buscar_consolidado_en(Path(__file__).resolve().parent)
        def_c = encontrados[0] if encontrados else def_c
    preguntar_s = interactivo and not args.santander and not args.todas
    preguntar_c = interactivo and not args.consolidado and not args.todas
    if preguntar_s or preguntar_c:
        decir("")
        decir("Rutas (puedes pegar la ruta con 'Copiar como ruta' del Explorador; Enter = la que se muestra)")
    # ---- Santander
    santander = def_s
    while True:
        if preguntar_s:
            r = preguntar("  1) Carpeta de Santander (con una carpeta por fecha)\n     [%s]: " % def_s)
            santander = _limpiar_ruta(r) or def_s
        if santander and santander.is_dir():
            dias = carpetas_por_dia(santander)
            decir("     -> %d carpetas por fecha%s" % (len(dias), (" (%s ... %s)" % (dias[0], dias[-1])) if dias
                                                        else ": OJO, no veo carpetas AAAA-MM-DD; se revisa igual"))
            break
        decir("     No existe esa carpeta: %s" % santander)
        if not preguntar_s:
            return None
    # ---- consolidado
    consolidado = def_c
    while True:
        if preguntar_c:
            r = preguntar("  2) Archivo del D-2.16 consolidado (copia local)\n     [%s]: " % (def_c or "no encontre uno"))
            consolidado = _limpiar_ruta(r) or def_c
        if consolidado and consolidado.is_dir():
            hay = buscar_consolidado_en(consolidado)
            if hay:
                consolidado = hay[0]
                decir("     -> en esa carpeta uso %s" % consolidado.name)
            else:
                decir("     En esa carpeta no hay un Excel con 'consolidado' en el nombre: pega la ruta del archivo.")
                consolidado = None
        if consolidado and consolidado.is_file():
            try:
                tam = consolidado.stat().st_size / 1048576.0
            except OSError:
                tam = 0
            decir("     -> %s (%.1f MB)" % (consolidado.name, tam))
            break
        if consolidado is None:
            decir("     No tengo un D-2.16 consolidado.")
        elif not consolidado.is_dir():
            decir("     No existe ese archivo: %s" % consolidado)
        if not preguntar_c:
            consolidado = None
            decir("  (sin D-2.16 consolidado: solo se arma lo que sale de los reportes de Santander)")
            break
        r2 = preguntar("     Enter para volver a pegar la ruta, o 'n' para seguir sin consolidado: ", "")
        if r2.strip().lower().startswith("n"):
            consolidado = None
            break
    guardar_rutas(santander, consolidado)
    return santander, (consolidado if consolidado and consolidado.is_file() else None)


def _main(args, interactivo, solo, hace):
    consolidado = None
    if args.buscar_en or args.todas_las_carpetas:
        # uso avanzado: buscar en carpetas indicadas (o en las 4 del oficio)
        raices = [Path(x.strip('"')) for x in (args.buscar_en or [])] or \
            [r for r in BUSCAR_EN_OFICIO if r.exists()]
        raices = [_limpiar_ruta(c) for c in (args.consolidado or [])] + raices
        if not raices:
            decir("No encontre las carpetas indicadas.")
            return 1
    else:
        rutas = pedir_rutas(args, interactivo)
        if rutas is None:
            decir("No encontre la carpeta de Santander. Indicala con --santander \"C:\\...\\MTM\\Santander\".")
            return 1
        santander, consolidado = rutas
        raices = ([consolidado] if consolidado else []) + [santander]
    # el resultado queda junto al consolidado (o donde se indique con --salida)
    if args.salida:
        base_salida = Path(args.salida.strip('"'))
    elif consolidado is not None:
        base_salida = consolidado.parent
    elif args.consolidado:
        base_salida = _limpiar_ruta(args.consolidado[0]).parent
    else:
        base_salida = OFICIO_D216 if OFICIO_D216.exists() else Path(__file__).resolve().parent
    decir("")
    decir("El resultado queda en: %s" % (base_salida / "Resultado valorizacion contraparte <fecha y hora>"))
    inv = Inventario(usar_memoria=not args.revisar_todo)

    def resumen():
        d = inv.fechas("d216")
        b = inv.fechas("banco")
        archivos_d = sorted({e["ruta"].name for e in inv.catalogo if e["tipo"] == "d216"})
        decir("  D-2.16:              %3d archivo(s)%s%s" % (
            len(archivos_d), (": " + ", ".join(archivos_d[:3]) + (" ..." if len(archivos_d) > 3 else ""))
            if archivos_d else "", ("; fechas_informe del %s al %s" % (ftxt(d[0]), ftxt(d[-1]))) if d else ""))
        decir("  Reportes Santander:  %3d cierres%s (forward %d, swap %d)" % (
            len(b), (" (del %s al %s)" % (ftxt(b[0]), ftxt(b[-1]))) if b else "", len(inv.fechas("banco", "FWD")),
            len(inv.fechas("banco", "SWAP"))))
        if inv.errores:
            decir("  No se pudieron leer %d archivos (ver Control del proceso.xlsx)" % len(inv.errores))

    decir("")
    decir("Revisando las carpetas...")
    t_cat = time.time()
    inv.catalogar(raices, base_salida / "Resultado valorizacion contraparte")
    inv.leer_consolidados()
    decir("  (revision de carpetas: %s)" % durar(time.time() - t_cat))
    decir("Encontre:")
    resumen()
    while interactivo and not args.todas and not inv.fechas("d216"):
        r = preguntar("No encontre el D-2.16 consolidado. Pega la ruta del archivo (o de su carpeta); Enter para "
                      "seguir sin el: ")
        if not r:
            break
        extra = Path(r.strip('"'))
        if not extra.exists():
            decir("  No existe: %s" % extra)
            continue
        inv.catalogar([extra], base_salida / "Resultado valorizacion contraparte")
        inv.leer_consolidados()
        decir("Ahora hay:")
        resumen()
    if not inv.fechas("banco"):
        decir("No encontre reportes de Santander (REPORTE MTM FORWARD / SWAP AFP CUPRUM). Revisa las carpetas.")
        return 1

    # ----- que fechas
    todas = plan_todas(args, inv)
    todas.con_anexo3 = hace("anexo3")
    preguntado = False
    if args.desde or args.hasta:
        plan = Plan(args.desde or DESDE, args.hasta or todas.hasta, todas.n3_ini, todas.n3_fin, todas.n3_etiqueta,
                    False)
        plan.con_anexo3 = hace("anexo3")
    elif args.todas or not interactivo:
        plan = todas
    else:
        decir("")
        decir("Que fechas quieres procesar?")
        decir("  Enter            = TODAS: %s" % todas.texto())
        decir("  una fecha        = prueba con un solo dia, ej. 05-08-2026")
        decir("  un rango         = ej. 14-10-2026 a 16-10-2026")
        plan = None
        while plan is None:
            r = preguntar("Fechas (Enter = todas): ")
            try:
                rango = leer_rango(r)
            except ValueError:
                decir("  No entiendo '%s'. Escribe dd-mm-aaaa o dd-mm-aaaa a dd-mm-aaaa, o Enter." % r)
                continue
            plan = todas if rango is None else plan_rango(*rango)
            plan.con_anexo3 = hace("anexo3")
            preguntado = True

    correos = args.correos or "correos" in solo        # solo si se pide (--correos)
    decir("")
    decir("Desde aqui corre sola%s." % (" (puede tardar: deja el PC encendido)" if not plan.prueba else ""))
    sufijo = ("_prueba_%s" % plan.desde.strftime("%Y%m%d") +
              ("_%s" % plan.hasta.strftime("%Y%m%d") if plan.hasta != plan.desde else "")) if plan.prueba else ""
    salida = base_salida / ("Resultado valorizacion contraparte %s%s" % (dt.datetime.now().strftime("%Y%m%d_%H%M%S"),
                                                                         sufijo))
    codigo, pr = ejecutar(args, inv, plan, salida, hace, correos)
    if interactivo and os.name == "nt" and codigo == 0:
        try:
            os.startfile(str(salida))
        except Exception:
            pass

    # ----- despues de una prueba: seguir con todas
    if preguntado and plan.prueba and codigo == 0 and interactivo:
        decir("")
        r = preguntar("Revisa la prueba (se abrio la carpeta). Si esta bien, la ejecuto ahora para TODAS las fechas "
                      "(%s). Seguir? (s/N): " % todas.texto(), "n")
        if r.lower() in ("s", "si"):
            decir("Desde aqui corre sola (puede tardar: deja el PC encendido).")
            salida2 = base_salida / ("Resultado valorizacion contraparte %s" %
                                     dt.datetime.now().strftime("%Y%m%d_%H%M%S"))
            codigo, pr = ejecutar(args, inv, todas, salida2, hace, correos)
            if os.name == "nt" and codigo == 0:
                try:
                    os.startfile(str(salida2))
                except Exception:
                    pass
    return codigo


if __name__ == "__main__":
    codigo = 1
    try:
        codigo = main()
    finally:
        if "--sin-pausa" not in sys.argv and sys.stdin is not None and sys.stdin.isatty():
            try:
                input("\nEnter para cerrar...")
            except (EOFError, KeyboardInterrupt):
                pass
    sys.exit(codigo)
