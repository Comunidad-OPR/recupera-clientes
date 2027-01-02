#!/usr/bin/env python3
"""Encuentra clientes que compraban seguido y dejaron de venir.

Hecho por OPR Solutions (oprsolutions.mx). Licencia MIT.
No usa internet ni manda datos a ningún lado. Solo necesita openpyxl para Excel.
"""
import argparse
import csv
import difflib
import io
import json
import re
import statistics
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta

MIN_VISITAS = 4  # con menos visitas no se puede saber el ritmo de alguien

COLUMNAS = {
    "fecha": ["fecha", "fecha de venta", "fecha venta", "dia", "date", "fecha de compra", "fecha pedido",
              "fecha de emision", "emision"],
    "cliente": ["cliente", "nombre", "nombre del cliente", "nombre cliente", "razon social", "customer",
                "comprador", "receptor", "nombre receptor", "paciente", "alumno", "socio"],
    "total": ["total", "importe", "monto", "venta", "total venta", "importe total", "pago", "cobrado", "amount",
              "total de la venta", "total cobrado"],
    "producto": ["producto", "concepto", "descripcion", "articulo", "servicio", "que compro", "product", "pedido"],
    "estado": ["estado", "estatus", "status"],
}
PRIVADAS = ["telefono", "celular", "whatsapp", "correo", "email", "rfc", "direccion", "domicilio", "tel", "mail"]
SIN_NOMBRE = {"", "publico general", "publico en general", "mostrador", "venta mostrador", "venta de mostrador",
              "cliente general", "general", "varios", "sin nombre", "na", "n a", "cliente", "contado", "x", "no se lee",
              "ilegible"}
MESES = {m: i for i, g in enumerate(
    ["ene enero jan", "feb febrero", "mar marzo", "abr abril apr", "may mayo", "jun junio", "jul julio",
     "ago agosto aug", "sep sept septiembre", "oct octubre", "nov noviembre", "dic diciembre dec"], 1)
    for m in g.split()}


class Problema(Exception):
    """Algo que la persona puede arreglar; el texto se le puede enseñar."""


def llano(v):
    s = unicodedata.normalize("NFKD", str(v if v is not None else ""))
    s = "".join(c for c in s if not unicodedata.combining(c)).lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


# ---------- lectura ----------

def leer_tablas(ruta):
    if ruta.lower().endswith((".xlsx", ".xlsm")):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise Problema("Falta openpyxl para leer Excel. Guarda el archivo como CSV y vuelve a intentar.")
        try:
            libro = load_workbook(ruta, data_only=True)
        except Exception as e:
            raise Problema(f"No se pudo abrir el Excel ({type(e).__name__}). Puede tener contraseña o estar dañado.")
        return [(h.title, [list(f) for f in h.iter_rows(values_only=True)]) for h in libro.worksheets]
    if ruta.lower().endswith((".xls", ".numbers", ".ods", ".pdf")):
        raise Problema("Ese formato no se puede leer directo. Ábrelo y guárdalo como .xlsx o .csv.")
    crudo = open(ruta, "rb").read()
    codigos = ("utf-8-sig", "cp1252", "latin-1")
    # Excel de Mac guarda "CSV (Macintosh)": un acento suyo entre letras se reconoce por estos bytes.
    # Si hay acentos de Windows (0xC0 a 0xFF) no es de Mac. Un apóstrofo o un guion largo solos tampoco cuentan.
    if not re.search(rb"[\xc0-\xff]", crudo) and re.search(
            rb"[A-Za-z][\x87\x8e\x9c]|[aeiouAEIOU]\x96[aeiou]|[cdfrCDFR]\x92a|\x97n(?![a-z])", crudo):
        codigos = ("utf-8-sig", "mac_roman")
    for cod in codigos:
        try:
            texto = crudo.decode(cod)
            break
        except UnicodeDecodeError:
            continue
    texto = texto.replace("\r\n", "\n").replace("\r", "\n")
    muestra = "\n".join(texto.splitlines()[:20])
    sep = max(",;\t|", key=muestra.count)
    return [("datos", list(csv.reader(io.StringIO(texto), delimiter=sep)))]


def ubicar_columnas(fila, forzadas):
    """Relaciona cada dato con el número de columna. Primero nombres iguales, luego parecidos."""
    enc = [llano(c) for c in fila]
    halladas = {}
    for dato, forz in forzadas.items():
        if forz:
            if llano(forz) not in enc:
                return {}
            halladas[dato] = enc.index(llano(forz))
    for exacto in (True, False):
        for dato, nombres in COLUMNAS.items():
            if dato in halladas:
                continue
            for n in nombres:
                pos = next((i for i, e in enumerate(enc) if i not in halladas.values() and e and
                            (e == n if exacto else re.search(rf"\b{n}\b", e)) and
                            not (not exacto and dato == "cliente" and
                                 re.search(r"\b(id|numero|no|producto|vendedor|" + "|".join(PRIVADAS) + r")\b", e))),
                           None)
                if pos is not None:
                    halladas[dato] = pos
                    break
    return halladas


def elegir_tabla(tablas, forzadas):
    mejor = None
    for hoja, filas in tablas:
        for i, fila in enumerate(filas[:25]):
            cols = ubicar_columnas(fila, forzadas)
            if {"fecha", "cliente"} <= cols.keys():
                puntos = (len({"total", "producto"} & cols.keys()), len(filas) - i)
                if mejor is None or puntos > mejor[0]:
                    mejor = (puntos, hoja, i, cols, filas)
                break
    if mejor is None:
        vistos = next((f for _, fs in tablas for f in fs if sum(c not in (None, "") for c in f) >= 2), [])
        raise Problema("No encontré las columnas de fecha y cliente. Encabezados que veo: "
                       + ", ".join(str(c) for c in vistos if c not in (None, "")) + ".")
    return mejor[1:]


def leer_total(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v or "").strip()
    negativo = s.startswith("(") or "-" in s
    s = re.sub(r"[^\d.,]", "", s)
    if not re.search(r"\d", s):
        return None
    if "," in s and "." in s:
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".") if re.fullmatch(r"\d+,\d{1,2}", s) else s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if negativo else n


def orden_fechas(valores):
    """dma, mda o None si no hay forma de saber."""
    dma = mda = pares = 0
    for v in valores:
        m = re.match(r"\s*(\d{1,2})[/\-. ](\d{1,2})[/\-. ]\d{2,4}", v) if isinstance(v, str) else None
        if m:
            a, b = int(m[1]), int(m[2])
            pares += 1
            dma += a > 12
            mda += b > 12
    if not pares:
        return "dma", False
    if dma and mda:
        return "dma", True
    if mda:
        return "mda", False
    return "dma", not dma


def leer_fecha(v, orden):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 30000 < v < 80000:
        return date(1899, 12, 30) + timedelta(days=int(v))
    s = str(v or "").strip()
    try:
        if m := re.match(r"(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})", s):
            return date(int(m[1]), int(m[2]), int(m[3]))
        if m := re.match(r"(\d{1,2})[/\-. ](\d{1,2})[/\-. ](\d{4}|\d{2})\b", s):
            a, b, y = int(m[1]), int(m[2]), int(m[3])
            y += 2000 if y < 100 else 0
            d, mes = (a, b) if orden == "dma" else (b, a)
            return date(y, mes, d)
        p = [x for x in llano(s).split() if x not in ("de", "del")]
        mes = next((MESES[x] for x in p if x in MESES), None)
        nums = [int(x) for x in p if x.isdigit()]
        if mes and len(nums) >= 2:
            return date(nums[1] + (2000 if nums[1] < 100 else 0), mes, nums[0])
    except ValueError:
        pass
    return None


# ---------- análisis ----------

def redondo(n):
    return round(n / 10) * 10 if n >= 100 else round(n)


def comparar(ruta, ventas, nombres, unir):
    """Revisa el Excel del mes pasado y dice quién de esa lista volvió a comprar."""
    salida = []
    for hoja, filas in leer_tablas(ruta):
        if llano(hoja) not in ("escribeles", "todavia a tiempo") or len(filas) < 5:
            continue
        enc = [llano(c) for c in filas[3]]
        for f in filas[4:]:
            d = dict(zip(enc, f))
            antes = leer_fecha(d.get("ultima compra"), "dma")
            clave = llano(d.get("cliente"))
            clave = unir.get(clave, clave)
            if not clave or not antes:
                continue
            nuevas = [(x, t) for x, t, _ in ventas.get(clave, []) if x > antes and (t is None or t >= 0)]
            salida.append({"cliente": str(d["cliente"]), "le_escribieron": str(d.get("ya le escribiste") or "sin apuntar"),
                           "regreso": bool(nuevas), "compras_desde_entonces": len({x for x, _ in nuevas}),
                           "gasto_desde_entonces": round(sum(t or 0 for _, t in nuevas), 2)})
    if not salida:
        raise Problema("El Excel anterior no parece ser uno de los que entrega esta herramienta.")
    return salida


def analizar(a):
    forzadas = {k: getattr(a, k) for k in ("fecha", "cliente", "total", "producto")}
    hoja, ini, cols, filas = elegir_tabla(leer_tablas(a.archivo), forzadas)
    avisos = []
    enc = [str(c or "") for c in filas[ini]]
    datos = [(n, f) for n, f in enumerate(filas[ini + 1:], ini + 2) if any(c not in (None, "") for c in f)]

    def celda(f, dato):
        i = cols.get(dato)
        return f[i] if i is not None and i < len(f) else None

    orden, dudoso = orden_fechas([celda(f, "fecha") for _, f in datos])
    if a.orden:
        orden, dudoso = a.orden, False
    if dudoso:
        avisos.append({"tipo": "fechas_dudosas",
                       "texto": "Las fechas se pueden leer como día/mes o como mes/día. Se leyeron como día/mes; "
                                "confírmalo antes de usar la lista."})

    unir = {}
    for u in a.unir or []:
        if "=" not in u:
            raise Problema('Para unir nombres escribe "Nombre que se queda=Otro nombre".')
        queda, otro = u.split("=", 1)
        unir[llano(otro)] = llano(queda)

    ventas, nombres = defaultdict(list), defaultdict(Counter)
    malos, sin_nombre, cancel, sin_total = [], 0, 0, 0
    for n, f in datos:
        cli = celda(f, "cliente")
        clave = llano(cli)
        fecha = leer_fecha(celda(f, "fecha"), orden)
        if fecha is None:
            if not (clave.startswith("total") or llano(celda(f, "fecha")).startswith("total")
                    or (not clave and celda(f, "fecha") in (None, ""))):
                malos.append({"renglon": n, "fecha": str(celda(f, "fecha") or ""), "cliente": str(cli or "")})
            continue
        if re.search(r"cancel|devol", llano(celda(f, "estado"))):
            cancel += 1
            continue
        if clave in SIN_NOMBRE or "no se lee" in clave or "ilegible" in clave:
            sin_nombre += 1
            continue
        clave = unir.get(clave, clave)
        total = leer_total(celda(f, "total")) if "total" in cols else None
        sin_total += "total" in cols and total is None
        nombres[clave][re.sub(r"\s+", " ", str(cli)).strip()] += 1
        ventas[clave].append((fecha, total, str(celda(f, "producto") or "").strip()))
    if not ventas:
        raise Problema("Encontré las columnas, pero ninguna venta con fecha y nombre de cliente. "
                       "Revisa que cada fecha traiga día, mes y año, por ejemplo 03/06/2026.")

    todas = [v[0] for vs in ventas.values() for v in vs]
    primera, ultima = min(todas), max(todas)
    try:
        hoy = date.fromisoformat(a.hoy) if a.hoy else ultima
    except ValueError:
        raise Problema(f'No entendí la fecha "{a.hoy}". Escríbela como año-mes-día, así: {ultima.isoformat()}.')
    if hoy < ultima:
        raise Problema(f"Hay ventas del {ultima.isoformat()}, después de la fecha indicada. "
                       "Revisa la fecha o el orden de día y mes.")

    grupos = {"se_fueron": [], "se_estan_alejando": [], "al_corriente": [], "pocas_compras": []}
    for clave, vs in ventas.items():
        # una devolución (total negativo) resta dinero, pero no cuenta como visita
        dias = sorted({f for f, t, _ in vs if t is None or t >= 0})
        if not dias:
            continue
        gasto = sum(t for _, t, _ in vs if t is not None)
        prods = Counter(p for f, t, p in vs if p and (t is None or t >= 0))
        c = {"cliente": max(nombres[clave].items(), key=lambda x: (x[1], x[0]))[0], "visitas": len(dias),
             "primera_compra": dias[0].isoformat(), "ultima_compra": dias[-1].isoformat(),
             "dias_sin_venir": (hoy - dias[-1]).days, "gasto_total": round(gasto, 2),
             "compraba": [p for p, _ in prods.most_common(2)]}
        if len(dias) < MIN_VISITAS:
            grupos["pocas_compras"].append(c)
            continue
        huecos = [(y - x).days for x, y in zip(dias, dias[1:])]
        ritmo = statistics.median(huecos)
        c["cada_cuantos_dias"] = round(ritmo)
        # al mes, mientras venía: del primer día al último, más un ciclo
        c["compraba_al_mes"] = redondo(gasto / max((dias[-1] - dias[0]).days + ritmo, 30) * 30) \
            if "total" in cols else None
        # Se fue si ya pasó el doble de su ritmo y también más que su ausencia más larga.
        limite = max(2 * ritmo, 1.25 * max(huecos), ritmo + 7)
        c["se_considera_ido_desde_dias"] = round(limite)
        if c["dias_sin_venir"] > limite:
            grupos["se_fueron"].append(c)
        elif c["dias_sin_venir"] > max(1.5 * ritmo, ritmo + 3):
            grupos["se_estan_alejando"].append(c)
        else:
            grupos["al_corriente"].append(c)
    por_mes = defaultdict(float)
    for vs in ventas.values():
        for f, t, _ in vs:
            por_mes[f"{f:%Y-%m}"] += t or 0
    regresaron = comparar(a.anterior, ventas, nombres, unir) if a.anterior else None
    for g in grupos.values():
        g.sort(key=lambda c: (-(c.get("compraba_al_mes") or 0), -c["visitas"], c["cliente"]))

    # nombres parecidos: solo importan si uno de los dos aparece en las listas
    interes = {llano(c["cliente"]) for g in ("se_fueron", "se_estan_alejando") for c in grupos[g]}
    claves, parecidos = sorted(ventas), []
    for i, x in enumerate(claves):
        for y in claves[i + 1:]:
            px, py = set(x.split()), set(y.split())
            igual = difflib.SequenceMatcher(None, x, y).ratio() >= 0.88 or \
                (len(px & py) >= 1 and (px < py or py < px))
            numerados = re.sub(r"\d", "", x) == re.sub(r"\d", "", y) and re.search(r"\d", x + y)
            if igual and not numerados and {x, y} & interes:
                parecidos.append([nombres[x].most_common(1)[0][0], nombres[y].most_common(1)[0][0]])
    if parecidos:
        avisos.append({"tipo": "nombres_parecidos", "pares": parecidos[:15],
                       "texto": "Estos nombres se parecen y pueden ser la misma persona. No se juntaron."})
    meses = (ultima - primera).days / 30.4
    if meses < 2.5 or len(todas) < 40:
        avisos.append({"tipo": "pocos_datos",
                       "texto": f"Hay {len(todas)} ventas en {(ultima - primera).days + 1} días. "
                                "Toma la lista como una pista; con seis meses sale mejor."})
    if malos:
        avisos.append({"tipo": "renglones_sin_leer", "cuantos": len(malos), "ejemplos": malos[:8],
                       "texto": f"Renglones fuera de la cuenta porque no se entiende la fecha: {len(malos)}."})
    if sin_nombre:
        avisos.append({"tipo": "sin_nombre", "cuantos": sin_nombre,
                       "texto": f"Ventas sin nombre de cliente, o de mostrador, que no se pueden seguir: {sin_nombre}."})
    if cancel:
        avisos.append({"tipo": "canceladas", "cuantos": cancel, "texto": f"Ventas canceladas que no se contaron: {cancel}."})
    if sin_total:
        avisos.append({"tipo": "sin_total", "cuantos": sin_total,
                       "texto": f"Ventas sin total legible, que cuentan como visita pero no como dinero: {sin_total}."})
    if "total" not in cols:
        avisos.append({"tipo": "sin_columna_total",
                       "texto": "No hay columna de total, así que la lista no dice cuánto compraba cada quien."})
    priv = [e for e in enc if any(re.search(rf"\b{p}\b", llano(e)) for p in PRIVADAS)]
    if priv:
        avisos.append({"tipo": "datos_privados", "columnas": priv,
                       "texto": "El archivo trae datos personales que no hacen falta. No se usaron; "
                                "la próxima vez conviene quitarlos."})

    perdido = [c["compraba_al_mes"] for c in grupos["se_fueron"] if c.get("compraba_al_mes")]
    return {
        "resumen": {"ventas_leidas": len(todas), "clientes": len(ventas), "desde": primera.isoformat(),
                    "hasta": ultima.isoformat(), "calculado_al": hoy.isoformat(),
                    "clientes_seguidos": sum(len(grupos[g]) for g in list(grupos)[:3]),
                    "se_fueron": len(grupos["se_fueron"]), "se_estan_alejando": len(grupos["se_estan_alejando"]),
                    "compraban_al_mes_los_que_se_fueron": sum(perdido) if "total" in cols else None,
                    "ventas_por_mes_con_nombre": {m: round(v) for m, v in sorted(por_mes.items())} if "total" in cols else None,
                    "hoja": hoja, "columnas": {k: enc[i] for k, i in cols.items()}},
        "avisos": avisos, **({"seguimiento": regresaron} if regresaron is not None else {}), **grupos}


# ---------- Excel ----------

def seguro(v):
    """Evita que un texto del archivo original se convierta en fórmula."""
    return "'" + v if isinstance(v, str) and v[:1] in ("=", "+", "-", "@") else v


def fecha_mx(iso):
    return date.fromisoformat(iso).strftime("%d/%m/%Y")


def escribir_excel(r, mensajes, ruta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    TINTA, ORO, CREMA = "121316", "C9A55C", "F6F3EC"
    borde = Border(bottom=Side(style="thin", color="D5D2CE"))
    por_nombre = {llano(k): v for k, v in mensajes.items()}
    libro = Workbook()

    def hoja(titulo, sub, clientes, nombre, seguimiento):
        h = libro.create_sheet(nombre)
        h.sheet_view.showGridLines = False
        campos = [("Cliente", 26, lambda c: c["cliente"]),
                  ("Venía cada", 13, lambda c: f'{c["cada_cuantos_dias"]} días' if "cada_cuantos_dias" in c else ""),
                  ("Última compra", 15, lambda c: date.fromisoformat(c["ultima_compra"])),
                  ("Días sin venir", 14, lambda c: c["dias_sin_venir"]),
                  ("Compraba al mes (aprox.)", 18, lambda c: c.get("compraba_al_mes")),
                  ("Qué compraba", 28, lambda c: ", ".join(c["compraba"]))]
        if seguimiento:
            campos += [("Mensaje (léelo antes de mandarlo)", 62,
                        lambda c: por_nombre.get(llano(c["cliente"]), "")),
                       ("¿Ya le escribiste?", 14, lambda c: ""), ("¿Regresó?", 12, lambda c: "")]
        h["A1"], h["A2"] = titulo, sub
        h["A1"].font = Font(name="Arial", size=18, bold=True, color=TINTA)
        h["A2"].font = Font(name="Arial", size=10, color="46443F")
        h.row_dimensions[1].height = 30
        for j, (t, ancho, _) in enumerate(campos, 1):
            c = h.cell(4, j, t)
            c.font = Font(name="Arial", size=10, bold=True, color="F0EEEC")
            c.fill = PatternFill("solid", fgColor=TINTA)
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left", indent=1)
            c.border = Border(bottom=Side(style="medium", color=ORO))
            h.column_dimensions[c.column_letter].width = ancho
        h.row_dimensions[4].height = 32
        for i, cli in enumerate(clientes, 5):
            for j, (t, _, saca) in enumerate(campos, 1):
                c = h.cell(i, j, seguro(saca(cli)))
                c.font = Font(name="Arial", size=10, bold=j == 1, color=TINTA)
                c.alignment = Alignment(wrap_text=True, vertical="top",
                                        indent=1,
                                        horizontal="left" if t != "Compraba al mes (aprox.)" else "right")
                c.border = borde
                if t == "Última compra":
                    c.number_format = "dd/mm/yyyy"
                elif t.startswith("Compraba"):
                    c.number_format = '"$"#,##0'
                elif t.startswith("¿"):
                    c.fill = PatternFill("solid", fgColor=CREMA)
            if seguimiento:
                h.row_dimensions[i].height = max(30, 14 * (1 + len(campos[6][2](cli)) // 58) + 6)
        if seguimiento and clientes:
            v = DataValidation(type="list", formula1='"Sí,No"', allow_blank=True)
            h.add_data_validation(v)
            v.add(f"H5:I{4 + len(clientes)}")
        h.freeze_panes = "B5"
        h.page_setup.orientation, h.page_setup.fitToWidth, h.page_setup.fitToHeight = "landscape", 1, 0
        h.sheet_properties.pageSetUpPr.fitToPage = True

    s = r["resumen"]
    al = fecha_mx(s["calculado_al"])
    hoja("Escríbeles primero", f"Compraban seguido y dejaron de venir. Calculado al {al}.", r["se_fueron"],
         "Escríbeles", True)
    hoja("Todavía a tiempo", "Siguen siendo clientes, pero ya se tardaron más de lo normal.", r["se_estan_alejando"],
         "Todavía a tiempo", True)
    hoja("Todos tus clientes", "Para que compares.",
         [c for g in ("se_fueron", "se_estan_alejando", "al_corriente", "pocas_compras") for c in r[g]], "Todos", False)
    h = libro.create_sheet("Cómo se calculó")
    h.sheet_view.showGridLines = False
    h.column_dimensions["A"].width = 100
    textos = ["Cómo se calculó",
              f"Se leyeron {s['ventas_leidas']} ventas de {s['clientes']} clientes, "
              f"del {fecha_mx(s['desde'])} al {fecha_mx(s['hasta'])}.",
              f"Cliente seguido: vino por lo menos {MIN_VISITAS} días distintos.",
              "Su ritmo: los días que normalmente pasan entre una visita y la siguiente (la mediana).",
              "Se fue: lleva más del doble de su ritmo sin venir, y también más que su ausencia más larga.",
              "Se está alejando: ya pasó una vez y media su ritmo.",
              "Compraba al mes: lo que gastaba mientras venía. Es venta, no ganancia.",
              *[v["texto"] for v in r["avisos"]], "Hecho con Recupera clientes, de OPR Solutions. oprsolutions.mx"]
    for i, t in enumerate(textos, 1):
        c = h.cell(i, 1, t)
        c.font = Font(name="Arial", size=18 if i == 1 else 10, bold=i == 1, color=TINTA)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    del libro["Sheet"]
    libro.save(ruta)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("archivo")
    for o in ("hoy", "fecha", "cliente", "total", "producto", "json", "excel", "mensajes", "anterior"):
        p.add_argument("--" + o)
    p.add_argument("--orden", choices=["dma", "mda"])
    p.add_argument("--unir", action="append")
    a = p.parse_args()
    try:
        r = analizar(a)
        msgs = json.load(open(a.mensajes, encoding="utf-8")) if a.mensajes else {}
        if msgs:
            lista = r["se_fueron"] + r["se_estan_alejando"]
            tengo = {llano(k) for k in msgs}
            sobran = [k for k in msgs if llano(k) not in {llano(c["cliente"]) for c in lista}]
            faltan = [c["cliente"] for c in lista if llano(c["cliente"]) not in tengo]
            if sobran or faltan:
                print(json.dumps({"mensajes_sin_cliente": sobran, "clientes_sin_mensaje": faltan},
                                 ensure_ascii=False), file=sys.stderr)
        if a.excel:
            escribir_excel(r, msgs, a.excel)
    except (Problema, FileNotFoundError) as e:
        texto = f"No encontré el archivo {e.filename}." if isinstance(e, FileNotFoundError) else str(e)
        print(json.dumps({"error": texto}, ensure_ascii=False))
        return 1
    corto = {**r, "al_corriente": len(r["al_corriente"]), "pocas_compras": len(r["pocas_compras"])}
    if a.json:
        json.dump(r, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(corto, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
