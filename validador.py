# -*- coding: utf-8 -*-
r"""
VALIDADOR - valorizacion_contraparte de Santander en el D-2.16 consolidado
=========================================================================
Revisa, fila por fila, que en valorizacion_contraparte de cada contrato de Santander (serie STD...) este el MTM
correcto del banco, en la unidad en que lo dejaste:

    esperado (USD) = MTM NETO CLP del reporte de Santander x -1 / tipo_cambio de la fila (columna M)

(el MTM NETO CLP viene en pesos y desde el lado del banco; x -1 lo pasa al lado del fondo; / tipo de cambio lo
deja en dolares). El contrato del banco se busca igual que en oficio_santander.py / Informe Diario: con el reporte
de la carpeta de ese dia, por fondo, tipo, moneda, nominal, vencimiento, precio / tasa y fecha de suscripcion.

Si una fila no calza, dice por que: falta el valor, quedo en miles de pesos o en pesos, signo invertido, x1000 de
mas o de menos, dividido por otro dolar (el del reporte de Santander), o el valor correcto quedo en otra columna.

Lee solo las dos rutas que le das (carpeta de Santander con una carpeta por fecha y el archivo del consolidado).
Deja el informe en una carpeta nueva junto al consolidado ("Validacion valorizacion contraparte <fecha y hora>") y
lo envia por correo (Outlook) a DESTINATARIO. No modifica el consolidado.

Necesita oficio_santander.py en la misma carpeta (usa su lectura de reportes y su pareo).

Uso:  doble clic en VALIDAR_SANTANDER.bat (pregunta las rutas; Enter = las de la vez anterior)
      python validar_valorizacion_santander.py --santander "C:\...\MTM\Santander" --consolidado "C:\...\x.xlsx"
      python validar_valorizacion_santander.py --desde 01-08-2026 --hasta 31-10-2026
      python validar_valorizacion_santander.py --sin-correo        (solo deja el Excel)
"""
import argparse
import collections
import datetime as dt
import os
import sys
import time
from pathlib import Path

VERSION = "1.0.0"
DESTINATARIO = "iperalta@cuprum.cl"
COLUMNA_TC = 13              # M: tipo_cambio (si el encabezado no se llama tipo_cambio)
TOLERANCIA_USD = 1.0         # diferencia aceptada por redondeo (USD); ademas 0,01% del monto

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
try:
    import oficio_santander as base
except ImportError:
    print("No encontre oficio_santander.py junto a esta script (%s). Copialo a esa carpeta." % AQUI)
    if sys.stdin is not None and sys.stdin.isatty():
        try:
            input("\nEnter para cerrar...")
        except (EOFError, KeyboardInterrupt):
            pass
    sys.exit(1)

decir = base.decir
num = base.num
ftxt = base.ftxt

OK = "OK"
OK_SIN_DATO = "OK: Santander no informa el contrato ese dia y quedo vacio / 0"


def calza(v, esperado):
    return v is not None and esperado is not None and \
        abs(v - esperado) <= max(TOLERANCIA_USD, abs(esperado) * 0.0001)


def diagnosticar(v, mtm, tc, tc_banco):
    """v = valor en valorizacion_contraparte; mtm = MTM NETO CLP del banco (pesos, lado banco); tc = columna M.
    -> (estado, esperado_usd)"""
    esperado = -mtm / tc if tc else None
    if not tc:
        return "REVISAR: la fila no tiene tipo de cambio (columna M); no se puede pasar a USD", None
    if v is None or v == 0:
        return "FALTA: Santander informa este contrato y valorizacion_contraparte esta vacia o en 0", esperado
    if calza(v, esperado):
        return OK, esperado
    pruebas = [
        (-mtm / 1000.0, "quedo en miles de pesos: falta x 1000 / tipo de cambio"),
        (-mtm, "quedo en pesos: falta / tipo de cambio"),
        (mtm / tc, "signo invertido: falta x -1"),
        (mtm / 1000.0, "signo invertido y en miles de pesos"),
        (-mtm / tc / 1000.0, "dividido por 1000 de mas"),
        (-mtm / tc * 1000.0, "multiplicado por 1000 de mas"),
    ]
    if tc_banco and abs(tc_banco - tc) > 0.005:
        pruebas.append((-mtm / tc_banco, "dividido por el dolar del reporte de Santander (%s) y no por la columna M "
                                         "(%s)" % (tc_banco, tc)))
    for valor, texto in pruebas:
        if calza(v, valor):
            return "ERROR: " + texto, esperado
    return "ERROR: no calza con el MTM de Santander (diferencia %s USD, %.1f%%)" % (
        "{:,.0f}".format(v - esperado).replace(",", "."), (v - esperado) / abs(esperado) * 100 if esperado else 0), \
        esperado


def otra_columna(fila, encabezado, excluir, esperado):
    """Si el valor esperado esta en otra columna de la fila (ej. quedo en la columna equivocada)."""
    for j, v in enumerate(fila):
        if j in excluir:
            continue
        x = num(v) if not isinstance(v, (dt.date, dt.datetime)) else None
        if x and calza(x, esperado):
            nombre = encabezado[j] if j < len(encabezado) and encabezado[j] is not None else None
            return base._letras(j + 1) + (" (%s)" % nombre if nombre else "")
    return None


def pedir_rutas(args, interactivo):
    antes = base.leer_rutas()
    def_s = base._limpiar_ruta(args.santander) or base._limpiar_ruta(antes.get("santander")) or base.BUSCAR_EN[0]
    def_c = base._limpiar_ruta(args.consolidado) or base._limpiar_ruta(antes.get("consolidado_validar")) or \
        base._limpiar_ruta(antes.get("consolidado"))
    santander, consolidado = def_s, def_c
    if interactivo:
        decir("")
        decir("Rutas (puedes pegar la ruta con 'Copiar como ruta' del Explorador; Enter = la que se muestra)")
    while True:
        if interactivo and not args.santander:
            santander = base._limpiar_ruta(base.preguntar(
                "  1) Carpeta de Santander (con una carpeta por fecha)\n     [%s]: " % def_s)) or def_s
        if santander and santander.is_dir():
            dias = base.carpetas_por_dia(santander)
            decir("     -> %d carpetas por fecha%s" % (len(dias), (" (%s ... %s)" % (dias[0], dias[-1])) if dias else ""))
            break
        decir("     No existe esa carpeta: %s" % santander)
        if not interactivo or args.santander:
            return None
    while True:
        if interactivo and not args.consolidado:
            consolidado = base._limpiar_ruta(base.preguntar(
                "  2) Consolidado a validar (el archivo con valorizacion_contraparte en USD)\n     [%s]: " %
                (def_c or "-"))) or def_c
        if consolidado and consolidado.is_file():
            decir("     -> %s" % consolidado.name)
            break
        decir("     No existe ese archivo: %s" % consolidado)
        if not interactivo or args.consolidado:
            return None
    try:
        datos = base.leer_rutas()
        datos["santander"] = str(santander)
        datos["consolidado_validar"] = str(consolidado)
        base.RUTAS_RECORDADAS.write_text(base.json.dumps(datos, ensure_ascii=True, indent=1), encoding="utf-8")
    except Exception:
        pass
    return santander, consolidado


def validar(args, santander, consolidado, desde, hasta):
    """-> (filas_resultado, resumen_por_dia, avisos)"""
    decir("")
    decir("Leyendo %s ..." % consolidado.name)
    t0 = time.time()
    filas = base.leer_filas(consolidado)
    d = base.D216(consolidado, filas)
    if not d.filas:
        raise RuntimeError("no reconozco el consolidado (busco fecha_informe, serie, unidades, "
                           "valorizacion_superintendencia y valorizacion_contraparte)")
    encabezado = filas[d.fila_enc - 1]
    claves = [base.clave(v) for v in encabezado]
    j_tc = claves.index("tipocambio") if "tipocambio" in claves else COLUMNA_TC - 1
    j_cp = d.col["cp"]
    decir("  %d filas (%d de Santander) en %s; tipo de cambio = columna %s (%s), valor = columna %s (%s)" % (
        len(d.filas), sum(1 for x in d.filas if base.es_santander(x)), base.durar(time.time() - t0),
        base._letras(j_tc + 1), encabezado[j_tc], base._letras(j_cp + 1), encabezado[j_cp]))
    fechas = [T for T in d.fechas() if (desde is None or T >= desde) and (hasta is None or T <= hasta)]
    if not fechas:
        raise RuntimeError("el consolidado no tiene fechas_informe en ese rango")
    decir("Revisando la carpeta de Santander...")
    inv = base.Inventario()
    inv.catalogar([santander])
    inv.d216.append(d)
    avisos = inv.cargar((fechas[0], fechas[-1]), (fechas[0] - dt.timedelta(days=10), fechas[-1]))
    ns = argparse.Namespace(cierre="carpeta", desde_garantias=None, reemplazar=False)
    pr = base.Proceso(ns, inv)
    resultado, resumen = [], []
    decir("Validando %d fechas (del %s al %s)..." % (len(fechas), ftxt(fechas[0]), ftxt(fechas[-1])))
    t0 = time.time()
    for k, T in enumerate(fechas, start=1):
        try:
            pr.procesar_dia(T)
        except Exception as ex:
            avisos.append("%s: no se pudo validar (%s)" % (ftxt(T), ex))
            continue
        dia = pr.dias.get(T)
        if not dia:
            continue
        cob = dia["cob"]
        reps = [inv.banco(t, cob) for t in ("FWD", "SWAP")] if cob else []
        tc_banco = next((r.usd for r in reps if r is not None and r.usd), None)
        tcs = collections.Counter()
        cuenta = collections.Counter()
        for x in dia["filas"]:
            r = dia["res"][id(x)]
            op = r.get("op")
            fila = filas[x["fila"] - 1]
            v = num(fila[j_cp]) if j_cp < len(fila) else None
            tc = num(fila[j_tc]) if j_tc < len(fila) else None
            if tc:
                tcs[tc] += 1
            otra = None
            if op is None or op["mtm"] is None:
                esperado = None
                if not v:
                    estado = OK_SIN_DATO
                else:
                    estado = "REVISAR: tiene valor pero el reporte de Santander de ese dia no trae el contrato (%s)" \
                             % r.get("cp_nota", "")
            else:
                estado, esperado = diagnosticar(v, op["mtm"], tc, tc_banco)
                if estado != OK and esperado is not None:
                    otra = otra_columna(fila, encabezado, {j_cp}, esperado)
                    if otra:
                        estado += " | el valor correcto esta en la columna %s" % otra
            clase = "ok" if estado.startswith("OK") else ("falta" if estado.startswith("FALTA") else
                                                         ("revisar" if estado.startswith("REVISAR") else "error"))
            cuenta[clase] += 1
            resultado.append(dict(T=T, fondo=x.get("fondo"), archivo=x.get("archivo"), hoja=x.get("hoja"),
                                  linea=x.get("linea"), serie=x.get("serie"), unidades=num(x.get("unidades")),
                                  valor=v, esperado=esperado, mtm=op["mtm"] if op else None, tc=tc,
                                  tc_banco=tc_banco, op=op["id"] if op else None,
                                  reporte=("%s cierre %s" % (op["reporte"].tipo, ftxt(op["reporte"].cob))) if op else "",
                                  estado=estado, clase=clase, fila=x["fila"]))
        resumen.append(dict(T=T, filas=len(dia["filas"]), cob=cob, tcs=tcs, tc_banco=tc_banco, libres=len(dia["libres"]),
                            **cuenta))
        if k % 10 == 0 or k == len(fechas):
            paso = time.time() - t0
            decir("    %d de %d fechas (%s%s)" % (k, len(fechas), base.durar(paso),
                                                 ("; faltan ~%s" % base.durar(paso / k * (len(fechas) - k)))
                                                 if k < len(fechas) else ""))
    return resultado, resumen, avisos + pr.avisos


def escribir_excel(resultado, resumen, avisos, consolidado, salida):
    e = base.estilos()
    wb = base.libro()
    ws = wb.active
    ws.title = "Resumen"
    tot = collections.Counter()
    for r in resumen:
        for k in ("filas", "ok", "falta", "error", "revisar"):
            tot[k] += r.get(k, 0)
    ws.append(["Validacion valorizacion_contraparte Santander - %s" % consolidado.name])
    ws["A1"].font = e["titulo"]
    ws.append(["Esperado (USD) = MTM NETO CLP del reporte de Santander x -1 / tipo_cambio de la fila (columna M). "
               "Generado el %s con validar_valorizacion_santander.py v%s" % (
                   dt.datetime.now().strftime("%d-%m-%Y %H:%M"), VERSION)])
    ws.append(["Total: %d contratos de Santander | OK %d | Falta valor %d | Error %d | Revisar %d" % (
        tot["filas"], tot["ok"], tot["falta"], tot["error"], tot["revisar"])])
    ws["A3"].font = e["negrita"]
    ws.append([])
    base.encabezado(ws, ["Fecha informe", "Contratos Santander", "OK", "Falta valor", "Error", "Revisar",
                         "Reporte usado (cierre)", "Tipo de cambio columna M", "Dolar del reporte Santander",
                         "Operaciones del banco no usadas"], [12, 10, 8, 9, 8, 8, 14, 22, 14, 12])
    for r in resumen:
        tcs = ", ".join("%s" % t for t, n in r["tcs"].most_common())
        ws.append([r["T"], r["filas"], r.get("ok", 0), r.get("falta", 0), r.get("error", 0), r.get("revisar", 0),
                   ftxt(r["cob"]), tcs + (" (OJO: mas de un tipo de cambio ese dia)" if len(r["tcs"]) > 1 else ""),
                   r["tc_banco"], r["libres"]])
        ws.cell(ws.max_row, 1).number_format = "dd-mm-yyyy"
        if r.get("falta") or r.get("error") or len(r["tcs"]) > 1:
            for c in ws[ws.max_row]:
                c.fill = e["rojo"] if r.get("error") else e["amarillo"]
    ws.freeze_panes = "A6"
    cols = ["Fecha informe", "Fondo", "archivo_xml", "Hoja", "Linea", "Serie", "Unidades",
            "valorizacion_contraparte (archivo)", "Esperado USD", "Diferencia USD", "MTM NETO CLP Santander",
            "Tipo de cambio (col. M)", "Dolar reporte Santander", "N operacion Santander", "Reporte", "Resultado",
            "Fila Excel"]
    anchos = [12, 6, 24, 6, 6, 24, 16, 16, 16, 14, 18, 10, 10, 14, 18, 70, 8]
    wp = wb.create_sheet("Problemas")
    base.encabezado(wp, cols, anchos)
    wd = wb.create_sheet("Detalle")
    base.encabezado(wd, cols, anchos)
    for x in resultado:
        fila = [x["T"], x["fondo"], x["archivo"], x["hoja"], x["linea"], x["serie"], x["unidades"], x["valor"],
                x["esperado"], (x["valor"] or 0) - x["esperado"] if x["esperado"] is not None else None, x["mtm"],
                x["tc"], x["tc_banco"], x["op"], x["reporte"], x["estado"], x["fila"]]
        wd.append(fila)
        if x["clase"] != "ok":
            wp.append(fila)
            wp.cell(wp.max_row, 16).fill = e["rojo"] if x["clase"] == "error" else e["amarillo"]
    for hoja in (wp, wd):
        for fila in hoja.iter_rows(min_row=2):
            fila[0].number_format = "dd-mm-yyyy"
        base.formato_numeros(hoja, (7, 8, 9, 10, 11))
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions
    wa = wb.create_sheet("Avisos")
    base.encabezado(wa, ["Aviso"], [140])
    for a in avisos:
        wa.append([a])
    return base.guardar(wb, salida / "Validacion valorizacion contraparte Santander.xlsx"), tot


def cuerpo_correo(resumen, resultado, tot, consolidado, ruta):
    def fmt(v):
        return "" if v is None else "{:,.0f}".format(v).replace(",", ".")
    estilo = "border:1px solid #999;padding:3px 6px;font-family:Calibri,Arial;font-size:10pt"
    filas = []
    for r in resumen:
        malo = r.get("falta", 0) or r.get("error", 0) or r.get("revisar", 0)
        filas.append("<tr%s><td style='%s'>%s</td><td style='%s'>%d</td><td style='%s'>%d</td><td style='%s'>%d</td>"
                     "<td style='%s'>%d</td><td style='%s'>%d</td><td style='%s'>%s</td></tr>" % (
                         " style='background:#FFF2CC'" if malo else "", estilo, ftxt(r["T"]), estilo, r["filas"],
                         estilo, r.get("ok", 0), estilo, r.get("falta", 0), estilo, r.get("error", 0), estilo,
                         r.get("revisar", 0), estilo, ", ".join(str(t) for t in r["tcs"])))
    problemas = [x for x in resultado if x["clase"] != "ok"][:25]
    lista = "".join("<li>%s Fondo %s %s (fila %d): archivo %s, esperado %s USD. %s</li>" % (
        ftxt(x["T"]), x["fondo"], x["serie"], x["fila"], fmt(x["valor"]), fmt(x["esperado"]), x["estado"])
        for x in problemas)
    veredicto = ("Todo calza: en todas las filas de Santander valorizacion_contraparte tiene el MTM de Santander "
                 "x -1 / tipo de cambio." if not (tot["falta"] or tot["error"] or tot["revisar"]) else
                 "Hay filas que no calzan: ver el detalle abajo y el Excel adjunto.")
    return ("<div style='font-family:Calibri,Arial;font-size:11pt'>"
            "<p><b>Validacion valorizacion_contraparte Santander</b><br>Archivo: %s</p>"
            "<p>Regla: esperado (USD) = MTM NETO CLP del reporte de Santander x -1 / tipo de cambio de la fila "
            "(columna M). Reporte de Santander: el de la carpeta de cada fecha.</p>"
            "<p><b>%s</b><br>Contratos de Santander: %d | OK %d | Falta valor %d | Error %d | Revisar %d</p>"
            "<table style='border-collapse:collapse'><tr><th style='%s'>Fecha</th><th style='%s'>Contratos</th>"
            "<th style='%s'>OK</th><th style='%s'>Falta</th><th style='%s'>Error</th><th style='%s'>Revisar</th>"
            "<th style='%s'>Tipo de cambio col. M</th></tr>%s</table>"
            "%s<p>Detalle completo en el adjunto (%s).</p></div>") % (
        consolidado.name, veredicto, tot["filas"], tot["ok"], tot["falta"], tot["error"], tot["revisar"],
        estilo, estilo, estilo, estilo, estilo, estilo, estilo, "".join(filas),
        ("<p><b>Primeras %d filas con problema:</b></p><ul>%s</ul>" % (len(problemas), lista)) if problemas else "",
        ruta.name)


def enviar_correo(destino, asunto, html, adjuntos):
    import win32com.client
    ol = win32com.client.Dispatch("Outlook.Application")
    m = ol.CreateItem(0)
    m.To = destino
    m.Subject = asunto
    m.HTMLBody = html
    for a in adjuntos:
        m.Attachments.Add(str(base.ruta_larga(a)))
    m.Send()


def main(argv=None):
    p = argparse.ArgumentParser(description="Valida valorizacion_contraparte de Santander en el D-2.16 consolidado")
    p.add_argument("--santander", help="carpeta de Santander con una carpeta por fecha")
    p.add_argument("--consolidado", help="archivo del consolidado a validar")
    p.add_argument("--desde", type=base.leer_fecha_arg)
    p.add_argument("--hasta", type=base.leer_fecha_arg)
    p.add_argument("--para", default=DESTINATARIO, help="a quien se envia el informe (por defecto %s)" % DESTINATARIO)
    p.add_argument("--sin-correo", action="store_true", help="no envia el correo (solo deja el Excel)")
    p.add_argument("--sin-pausa", action="store_true")
    args = p.parse_args(argv)
    interactivo = sys.stdin is not None and sys.stdin.isatty() and not args.sin_pausa
    decir("VALIDADOR valorizacion_contraparte SANTANDER  (validar_valorizacion_santander.py v%s)" % VERSION)
    decir("=" * 78)
    rutas = pedir_rutas(args, interactivo)
    if rutas is None:
        return 1
    santander, consolidado = rutas
    desde, hasta = args.desde, args.hasta
    if interactivo and not (desde or hasta):
        while True:
            r = base.preguntar("  3) Fechas a validar (Enter = todas; o dd-mm-aaaa, o dd-mm-aaaa a dd-mm-aaaa): ")
            try:
                rango = base.leer_rango(r)
                break
            except ValueError:
                decir("     No entiendo '%s'." % r)
        if rango:
            desde, hasta = rango
    salida = consolidado.parent / ("Validacion valorizacion contraparte %s" %
                                   dt.datetime.now().strftime("%Y%m%d_%H%M%S"))
    decir("El informe queda en: %s" % salida)
    base.mantener_encendido(True)
    try:
        resultado, resumen, avisos = validar(args, santander, consolidado, desde, hasta)
        base.ruta_larga(salida).mkdir(parents=True, exist_ok=True)
        ruta, tot = escribir_excel(resultado, resumen, avisos, consolidado, salida)
    except Exception as ex:
        decir("")
        decir("ERROR: %s" % ex)
        return 1
    finally:
        base.mantener_encendido(False)
    decir("")
    decir("Contratos de Santander: %d | OK %d | Falta valor %d | Error %d | Revisar %d" % (
        tot["filas"], tot["ok"], tot["falta"], tot["error"], tot["revisar"]))
    decir("  -> %s" % ruta)
    if not args.sin_correo:
        fechas = [r["T"] for r in resumen]
        asunto = "Validacion valorizacion contraparte Santander: %d de %d OK (%s al %s)" % (
            tot["ok"], tot["filas"], ftxt(fechas[0]) if fechas else "", ftxt(fechas[-1]) if fechas else "")
        try:
            enviar_correo(args.para, asunto, cuerpo_correo(resumen, resultado, tot, consolidado, ruta), [ruta])
            decir("  Correo enviado a %s" % args.para)
        except Exception as ex:
            decir("  No pude enviar el correo (%s). El informe quedo en la carpeta." % ex)
    if os.name == "nt" and interactivo:
        try:
            os.startfile(str(salida))
        except Exception:
            pass
    return 0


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
