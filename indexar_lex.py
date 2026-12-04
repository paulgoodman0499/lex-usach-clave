#!/usr/bin/env python3
"""
Indexador del repositorio LEX de Contraloría Universitaria USACH.

Fuente oficial: https://documentos.contraloria.usach.cl/publics/normativa_interna.php
(buscador público de normativa interna mantenido por el Departamento de Control de Legalidad).

Modos:
  indice   Recorre el buscador LEX y registra cada ficha (tipo, número, fecha, resumen,
           enlace a la ficha y al PDF). Es el modo principal.
  barrido  Prueba números de resolución de un año en el servidor de PDF
           (files/lex/R<aa><número>.pdf) para detectar documentos publicados que no
           aparecen en el índice. Solo registra existencia y enlace; opcionalmente lee
           el encabezado del PDF.

Salida: datos/lex.csv (base acumulada) y salida/LEX_USACH.xlsx (para descargar).

Buenas prácticas incorporadas: pausa entre consultas, identificación del agente,
reanudación incremental (no vuelve a consultar fichas ya registradas) y solo metadatos.
"""
import argparse
import csv
import datetime as dt
import html
import io
import os
import re
import sys
import time
import json
import unicodedata

import requests

BASE = "https://documentos.contraloria.usach.cl/publics/normativa_interna.php"
FILES = "https://documentos.contraloria.usach.cl/files/lex/"
UA = "LEX-USACH-indexador/1.0 (Departamento de Promocion del Cumplimiento USACH)"
CSV_PATH = os.path.join("datos", "lex.csv")
XLSX_PATH = os.path.join("salida", "LEX_USACH.xlsx")
CAMPOS = ["clave", "tipo", "numero", "fecha", "anio", "resumen", "enlace_pdf",
          "enlace_ficha", "origen", "estado_pdf", "registrado", "vigente", "capitulo", "materias", "copia_dpc", "link_caido"]
PORTAL_PATH = os.path.join("docs", "data.json")
CAPITULOS = {"EDUSUP": "Educación superior", "GOBCEN": "Gobierno central", "REGPER": "Régimen de personal",
             "REGPAT": "Régimen patrimonial", "ORGACA": "Organización académica", "ESTUSA": "Estatuto USACH",
             "ESTADM": "Estatuto administrativo", "REGEST": "Régimen de estudio", "REGACA": "Régimen académico",
             "REGARA": "Régimen de aranceles", "NORTIT": "Normas de titulación", "PLANES": "Planes de estudios"}
TIPOS = {"RESOLUCION": "RES", "DECRETO": "DEC", "CIRCULAR": "CIR", "LEY": "LEY",
         "DECRETO CON FUERZA DE LEY": "DFL"}

S = requests.Session()
S.headers["User-Agent"] = UA


def _n(s):
    return unicodedata.normalize("NFD", s).encode("ascii", "ignore").decode().lower()


# Categorías temáticas asignadas por palabras clave del resumen (orientativas, no oficiales).
CATEGORIAS = [
 ("Reglamentos, políticas y normas generales", r"reglamento|\bnormas?\b|normativa|politica|protocolo|procedimiento|manual|instructivo|estatuto|codigo de|directrices|lineamientos|modelo de|modelo educativo|orientaciones|imparte instrucciones|instruye|circular|deberes"),
 ("Organización y estructura", r"estructura|organigrama|crea (el |la |los |las )?(departamento|direccion|unidad|centro|instituto|escuela|facultad|oficina|programa institucional|vicerrectoria|area|seccion)|suprime|fusiona|dependencia|organiza|crea (en|escuela|archivo)|denominacion|cambia nombre"),
 ("Autoridades, delegaciones y designaciones", r"delega|designa|nombra|subroga|autoridad|decano|rector|director|consejer|integrantes"),
 ("Elecciones y cuerpos colegiados", r"elecci|claustro|consejo|comite|comision|votaci|padron|convoca"),
 ("Planes, programas y cursos", r"plan(es)? de estudio|malla|carrera|asignatura|\bcurso|programa|diplomado|postitulo|magister|doctorado|especialidad|licenciatura"),
 ("Títulos y grados", r"titul|grado academico|\bgrados?\b|licenciatura|certificado|diploma\b|egreso|habilitacion profesional"),
 ("Becas y beneficios estudiantiles", r"\bbecas?\b|beneficio|credito|ayuda estudiantil|gratuidad|exencion|rebaja|alimentacion|residencia|estimulo"),
 ("Admisión, cupos y vacantes", r"admision|\bcupos?\b|vacante|ingreso|puntaje|ponderacion|seleccion|postulacion"),
 ("Aranceles y matrícula", r"arancel|matricula|derechos? de|valores|cobro"),
 ("Calendario y régimen académico", r"calendario|periodo academico|semestre|regimen de estudio|evaluacion academica|carga academica|jerarquizacion|carrera academica"),
 ("Personal y remuneraciones", r"remunerac|asignacion|\bbono|bonificac|planta|\bcargos?\b|contrata|jornada|honorario|encasillamiento|escalafon|retiro|feriado|cometido|funcionari|personal|sueldo|grado eus|calificaci"),
 ("Convenios y colaboración", r"convenio|acuerdo de colaboracion|memorandum|cooperacion|conveio|covenio"),
 ("Contratos, compras y bienes", r"contrato|licitaci|compra|adquisici|trato directo|inmueble|comodato|arriendo|arrendamiento|donaci|bienes|inventario|concesion|obra"),
 ("Presupuesto y finanzas", r"presupuest|traspaso|fondos?\b|cuenta corriente|\bpago|deuda|financ|tesoreria|aporte|monto|recursos|cuentas? (corriente|bancaria)|cta\.? corriente"),
 ("Sumarios, investigaciones y disciplina", r"sumari|investigacion sumaria|disciplin|sancion|amonestacion|destitucion|expulsion|suspende provisionalmente|suspension de estudiante"),
 ("Probidad, transparencia y lobby", r"lobby|transparencia|probidad|reservad|conflictos? de interes|acoso|integridad|etica|datos personales|prevencion de delitos|declaracion de (intereses|patrimonio)|cumplimiento|denuncia"),
 ("Premios y distinciones", r"premio|distincion|emerito|honoris|medalla|reconocimiento"),
 ("Modificaciones, rectificaciones y derogaciones", r"^\W*(modific|rectific|complement|deroga|deja sin efecto|dejase sin efecto|amplia|prorroga|reemplaza)|deroga|deja sin efecto|dejese sin efecto|sustituye"),
]
CR = [(a, re.compile(b)) for a, b in CATEGORIAS]
def categorizar(t):
    x = _n(t)
    if x.startswith("no hay registro") or not x.strip(): return ["Sin resumen"]
    c = [a for a, r in CR if r.search(x)]
    return c or ["Otras materias"]


def get(url, pausa):
    for intento in range(3):
        try:
            r = S.get(url, timeout=40)
            time.sleep(pausa)
            return r
        except requests.RequestException:
            time.sleep(5 * (intento + 1))
    return None


def limpiar(t):
    t = html.unescape(re.sub(r"<[^>]+>", " ", t))
    return re.sub(r"\s+", " ", t).strip()


def cargar():
    if not os.path.exists(CSV_PATH):
        return {}
    with open(CSV_PATH, encoding="utf-8") as f:
        base = {r["clave"]: r for r in csv.DictReader(f)}
    for r in base.values():
        for c in CAMPOS:
            if r.get(c) is None:
                r[c] = ""
    return base


def guardar(base):
    os.makedirs("datos", exist_ok=True)
    filas = sorted(base.values(), key=lambda r: (r["fecha"], r["tipo"], int(r["numero"] or 0)),
                   reverse=True)
    with open(CSV_PATH, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=CAMPOS)
        w.writeheader()
        w.writerows(filas)


FILA = re.compile(
    r'href="(normativa_interna\.php\?opc=detalle[^"]+)">\s*(.*?)\s*</a>.*?'
    r"Resumen</div>\s*<div class='table_cell_full'>(.*?)</div>", re.S)
DOC = re.compile(r"^(.*?)\s+NRO:\s*(\d+)\s+DEL\s+(\d{4}-\d{2}-\d{2})", re.S)


def datos_ficha(texto):
    """Extrae de la ficha si el documento figura vigente y sus materias asignadas."""
    t = re.sub(r"<script.*?</script>|<style.*?</style>", "", texto, flags=re.S)
    x = html.unescape(re.sub(r"<[^>]+>", "|", t))
    x = re.sub(r"\s*\|[\s|]*", " | ", x)
    vig = re.search(r"\| Vigente \| (.*?) \|", x)
    mat = re.search(r"\| Materias \| (.*?) \| Unidades", x)
    v = vig.group(1).strip().lower() if vig else ""
    m = mat.group(1).strip() if mat else ""
    return ("Sí" if v.startswith("s") else "No" if v.startswith("n") else ""), ("" if m.lower().startswith("no hay") else m)


def modo_capitulos(base, args):
    """Etiqueta cada documento con el capítulo temático oficial del buscador LEX."""
    marcas = {}
    for cod, nom in CAPITULOS.items():
        pagina = 1
        while True:
            r = get(f"{BASE}?tipo=&ano=&capitulo={cod}&materia=&num=&cc=&palabra=&page={pagina}", args.pausa)
            if r is None or r.status_code != 200:
                break
            filas = FILA.findall(r.text)
            if not filas:
                break
            for href, doc, resumen in filas:
                m = DOC.match(limpiar(doc))
                if not m:
                    continue
                tipo_txt, num, fecha = m.groups()
                tipo = TIPOS.get(tipo_txt.strip().upper(), tipo_txt.strip()[:3].upper())
                marcas.setdefault(f"{tipo}-{num}-{fecha[:4]}", set()).add(nom)
            pagina += 1
        print(f"Capítulo {nom}: listo")
    for clave, r in base.items():
        r["capitulo"] = "; ".join(sorted(marcas.get(clave, [])))
    return len(marcas)


def exportar_portal(base):
    """Genera docs/data.json para el portal web (GitHub Pages)."""
    nombres = [c for c, _ in CATEGORIAS] + ["Sin resumen", "Otras materias"]
    idx = {c: i for i, c in enumerate(nombres)}
    caps = list(CAPITULOS.values())
    cidx = {c: i for i, c in enumerate(caps)}
    filas = []
    for r in base.values():
        if r["anio"] == "9999":
            continue
        pdf = r["enlace_pdf"].replace("https://documentos.contraloria.usach.cl/files/", "")
        q = r["enlace_ficha"].split("?", 1)[1] if "?" in r["enlace_ficha"] else ""
        filas.append([r["tipo"], int(r["numero"]) if r["numero"].isdigit() else r["numero"],
                      (r["fecha"] or r.get("anio", "")) if r["anio"] != "1899" else "", r["resumen"], pdf, q,
                      1 if "solicitar copia" in r["estado_pdf"].lower() else 0,
                      {"Sí": 1, "No": 0}.get(r.get("vigente", ""), -1),
                      [cidx[c] for c in r.get("capitulo", "").split("; ") if c in cidx],
                      [idx[c] for c in categorizar(r["resumen"])],
                      re.sub(r"\s*-\s*", "; ", r.get("materias", "")).strip("; "),
                      1 if r["origen"] == "drive" else 0,
                      r.get("copia_dpc", "") if r["origen"] != "drive" else "",
                      1 if r.get("link_caido") else 0])
    filas.sort(key=lambda x: (x[2] or "0000", x[1] if isinstance(x[1], int) else 0), reverse=True)
    os.makedirs("docs", exist_ok=True)
    meta = {"actualizado": dt.datetime.now().strftime("%d-%m-%Y"), "categorias": nombres, "capitulos": caps}
    with open(PORTAL_PATH, "w", encoding="utf-8") as f:
        f.write('{"meta":' + json.dumps(meta, ensure_ascii=False) + ',"docs":[\n')
        f.write(",\n".join(json.dumps(x, ensure_ascii=False) for x in filas))
        f.write("\n]}")
    print(f"Portal: {PORTAL_PATH} ({len(filas)} registros)")


DRIVE_ENTRADA = re.compile(
    r'<a href="(https://drive\.google\.com/(?:file/d/([\w-]+)|drive/folders/([\w-]+))[^"]*)".*?'
    r'<div class="flip-entry-title">(.*?)</div>', re.S)
NOMBRE_DPC = re.compile(r"^REX\s+(\d+|s-n)-(\d{4})(?:\s+\((\d{2})-(\d{2})-(\d{4})\))?\s+(.*?)\.pdf$", re.I)


def leer_carpeta_drive(fid, pausa, ruta="", vistas=None):
    """Lee una carpeta pública de Google Drive (y sus subcarpetas) sin credenciales."""
    vistas = vistas if vistas is not None else set()
    if fid in vistas:
        return []
    vistas.add(fid)
    r = get(f"https://drive.google.com/embeddedfolderview?id={fid}", pausa)
    if r is None or r.status_code != 200:
        print(f"Drive: no se pudo leer la carpeta {fid}", file=sys.stderr)
        return []
    out = []
    for _, archivo, carpeta, titulo in DRIVE_ENTRADA.findall(r.text):
        titulo = html.unescape(titulo).strip()
        if carpeta:
            out += leer_carpeta_drive(carpeta, pausa, ruta + titulo + "/", vistas)
        elif archivo and titulo.lower().endswith(".pdf"):
            out.append((titulo, f"https://drive.google.com/file/d/{archivo}/view", ruta))
    return out


def modo_drive(base, args):
    """Incorpora los PDF del Archivo DPC (carpeta pública en Drive) nombrados 'REX N-AAAA (dd-mm-aaaa) MATERIA.pdf'."""
    ids = [x.strip() for x in (args.drive or os.environ.get("DRIVE_FOLDER_ID", "")).split(",") if x.strip()]
    if not ids:
        print("Drive: no se indicó carpeta (DRIVE_FOLDER_ID)."); return 0
    archivos = []
    for fid in ids:
        archivos += leer_carpeta_drive(fid, args.pausa)
    previos = {k for k, r in base.items() if r["origen"] == "drive"}
    copias_previas = {k for k, r in base.items() if r.get("copia_dpc")}
    vistos, copias, nuevos, omitidos = set(), set(), 0, []
    for nombre, enlace, ruta in archivos:
        m = NOMBRE_DPC.match(nombre)
        if not m:
            omitidos.append(nombre); continue
        num, anio, dd, mm, aa, materia = m.groups()
        num = "" if num.lower() == "s-n" else str(int(num))
        clave = f"RES-{num or 's/n'}-{anio}"
        if clave in base and base[clave]["origen"] != "drive":
            base[clave]["copia_dpc"] = enlace  # ya publicada en LEX: se conserva la ficha oficial y se agrega la copia DPC
            copias.add(clave); continue
        fecha = f"{aa}-{mm}-{dd}" if aa else ""
        if clave not in base: nuevos += 1
        vistos.add(clave)
        base[clave] = {
            "clave": clave, "tipo": "RES", "numero": num, "fecha": fecha, "anio": anio,
            "resumen": materia.strip(), "enlace_pdf": enlace, "enlace_ficha": "", "origen": "drive",
            "estado_pdf": "Archivo DPC (Drive)", "registrado": (base.get(clave) or {}).get("registrado") or dt.date.today().isoformat(),
            "vigente": "", "capitulo": "", "materias": "", "copia_dpc": enlace}
    for k in previos - vistos:
        del base[k]  # ya no está en la carpeta
    for k in copias_previas - copias - vistos:
        if k in base: base[k]["copia_dpc"] = ""
    print(f"Drive: {len(archivos)} PDF leídos, {len(vistos)} incorporados ({nuevos} nuevos), "
          f"{len(copias)} ya en LEX con copia DPC agregada, {len(omitidos)} con nombre no estándar")
    for o in omitidos[:20]: print("  nombre no estándar:", o)
    return len(vistos) + len(copias)


def modo_verificar(base, args):
    """Revisa si cada enlace PDF del servidor LEX responde. Marca link_caido con la fecha de detección (vacío si responde)."""
    from concurrent.futures import ThreadPoolExecutor
    objetivos = [r for r in base.values() if r["enlace_pdf"].startswith("https://documentos.contraloria.usach.cl/files/")]
    def probar(r):
        for intento in range(2):
            try:
                x = S.head(r["enlace_pdf"], timeout=30, allow_redirects=True)
                if x.status_code == 405:
                    x = S.get(r["enlace_pdf"], timeout=30, stream=True, headers={"Range": "bytes=0-0"}); x.close()
                return r, x.status_code
            except requests.RequestException:
                time.sleep(3)
        return r, None
    caidos = ok = sin_resp = 0
    hoy = dt.date.today().isoformat()
    with ThreadPoolExecutor(max_workers=6) as ex:
        for r, cod in ex.map(probar, objetivos):
            if cod is None:
                sin_resp += 1
            elif cod in (404, 410):
                r["link_caido"] = r.get("link_caido") or hoy; caidos += 1
            elif cod < 400:
                r["link_caido"] = ""; ok += 1
            else:
                sin_resp += 1
    for r in base.values():
        if not r["enlace_pdf"].startswith("https://documentos.contraloria.usach.cl/files/"):
            r["link_caido"] = ""
    print(f"Enlaces revisados: {len(objetivos)} · responden: {ok} · caídos: {caidos} · sin respuesta (se mantiene lo anterior): {sin_resp}")
    return caidos


def normalizar_pdf(pdf):
    """Corrige enlaces anómalos de la ficha: URL externa incrustada o aviso de copia en Archivo Central."""
    if "Solicitar copia" in pdf:
        return "", "Sin PDF: solicitar copia a Archivo Central"
    if "/lex/http" in pdf:
        return pdf.split("/lex/", 1)[1], "Enlazado en ficha (sitio externo)"
    return pdf, ""


def modo_indice(base, args):
    nuevos = 0
    pagina = 1
    params = f"tipo={args.tipo}&ano={args.anio or ''}&capitulo=&materia=&num=&cc=&palabra="
    while True:
        r = get(f"{BASE}?{params}&page={pagina}", args.pausa)
        if r is None or r.status_code != 200:
            print(f"Página {pagina}: sin respuesta; se detiene.", file=sys.stderr)
            break
        filas = FILA.findall(r.text)
        if not filas:
            break
        for href, doc, resumen in filas:
            m = DOC.match(limpiar(doc))
            if not m:
                continue
            tipo_txt, num, fecha = m.groups()
            tipo = TIPOS.get(tipo_txt.strip().upper(), tipo_txt.strip()[:3].upper())
            clave = f"{tipo}-{num}-{fecha[:4]}"
            ficha = BASE.rsplit("/", 1)[0] + "/" + html.unescape(href)
            prev = base.get(clave)
            if prev and prev["origen"] == "indice" and (
                    args.sin_detalle or ((prev["enlace_pdf"] or prev["estado_pdf"].startswith("Sin PDF"))
                                         and prev.get("vigente"))):
                continue
            pdf, nota, vig, mat = "", "", "", ""
            if not args.sin_detalle:
                d = get(ficha, args.pausa)
                if d is not None:
                    enl = re.findall(r'href="\.\./files/([^"]+\.pdf)"', d.text, re.I)
                    pdf = FILES.rsplit("lex/", 1)[0] + enl[0] if enl else ""
                    pdf, nota = normalizar_pdf(pdf)
                    vig, mat = datos_ficha(d.text)
            base[clave] = {
                "clave": clave, "tipo": tipo, "numero": num, "fecha": fecha,
                "anio": fecha[:4], "resumen": limpiar(resumen), "enlace_pdf": pdf,
                "enlace_ficha": ficha, "origen": "indice",
                "estado_pdf": ("Pendiente (ficha no revisada)" if args.sin_detalle
                               else nota or ("Enlazado en ficha" if pdf else "Sin PDF en ficha")),
                "registrado": dt.date.today().isoformat(), "vigente": vig,
                "capitulo": (prev or {}).get("capitulo", ""), "materias": mat}
            nuevos += 1
        print(f"Página {pagina}: {len(filas)} fichas (nuevas acumuladas: {nuevos})")
        if args.max_paginas and pagina >= args.max_paginas:
            break
        pagina += 1
        if nuevos and pagina % 5 == 0:
            guardar(base)
    return nuevos


def encabezado_pdf(contenido):
    """Lee la primera página: título en mayúsculas y timbre 'SANTIAGO, dd/mm/aaaa - N'."""
    try:
        from pypdf import PdfReader
        texto = PdfReader(io.BytesIO(contenido)).pages[0].extract_text() or ""
    except Exception:
        return "", ""
    fecha = ""
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})\s*-\s*\d+", texto)
    if m:
        fecha = f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    titulo = []
    for l in lineas:
        if l.upper().startswith("SANTIAGO") or l.upper().startswith("VISTOS"):
            break
        if l.isupper() and not re.match(r"^(REP[ÚU]BLICA|UNIVERSIDAD|RECTOR|VICERRECTOR|DIRECCI|SECRETAR|CONTRALOR|EXENTO)", l):
            titulo.append(l)
    return " ".join(titulo)[:400], fecha


def modo_barrido(base, args):
    aa = str(args.anio)[-2:]
    nuevos = 0
    for n in range(args.desde, args.hasta + 1):
        clave = f"RES-{n}-{args.anio}"
        if clave in base:
            continue
        url = f"{FILES}R{aa}{n}.pdf"
        r = get(url, args.pausa)
        if r is None or r.status_code != 200 or b"%PDF" not in r.content[:1024]:
            continue
        titulo, fecha = encabezado_pdf(r.content) if args.leer_pdf else ("", "")
        base[clave] = {
            "clave": clave, "tipo": "RES", "numero": str(n), "fecha": fecha,
            "anio": str(args.anio), "resumen": titulo or "(no indexada; leer PDF)",
            "enlace_pdf": url, "enlace_ficha": "", "origen": "barrido",
            "estado_pdf": "Publicado, no indexado en LEX" if titulo or not args.leer_pdf
            else "Publicado; texto no legible (posible escaneo)",
            "registrado": dt.date.today().isoformat(), "vigente": "", "capitulo": "", "materias": ""}
        nuevos += 1
        print(f"R{aa}{n}: encontrada")
        if nuevos % 25 == 0:
            guardar(base)
    return nuevos


def exportar_excel(base, anio=None, ruta=XLSX_PATH):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    os.makedirs("salida", exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "LEX"
    cab = ["Tipo", "Número", "Fecha", "Año", "Resumen / materia", "PDF", "Ficha LEX",
           "Origen", "Estado del PDF", "Registrado el", "Vigente", "Capítulo LEX", "Categorías (orientativas)"]
    ws.append(cab)
    filas = sorted((r for r in base.values() if not anio or r["anio"] == str(anio)),
                   key=lambda r: (r["fecha"] or r["anio"], int(r["numero"] or 0)), reverse=True)
    for r in filas:
        fecha = None
        if r["fecha"]:
            try:
                fecha = dt.date.fromisoformat(r["fecha"])
            except ValueError:
                fecha = None
        ws.append([r["tipo"], int(r["numero"]) if r["numero"].isdigit() else r["numero"],
                   fecha, int(r["anio"]) if r["anio"].isdigit() else r["anio"], r["resumen"],
                   "Abrir PDF" if r["enlace_pdf"] else "", "Ver ficha" if r["enlace_ficha"] else "",
                   {"indice": "Índice LEX", "drive": "Archivo DPC (Drive)"}.get(r["origen"], "Barrido de números"),
                   r["estado_pdf"], r["registrado"], r.get("vigente", ""), r.get("capitulo", ""),
                   "; ".join(categorizar(r["resumen"]))])
        fila = ws.max_row
        if r["enlace_pdf"]:
            ws.cell(fila, 6).hyperlink = r["enlace_pdf"]
            ws.cell(fila, 6).font = Font(color="0563C1", underline="single")
        if r["enlace_ficha"]:
            ws.cell(fila, 7).hyperlink = r["enlace_ficha"]
            ws.cell(fila, 7).font = Font(color="0563C1", underline="single")
        ws.cell(fila, 3).number_format = "dd-mm-yyyy"
        ws.cell(fila, 5).alignment = Alignment(wrap_text=True, vertical="top")
    for c in range(1, len(cab) + 1):
        h = ws.cell(1, c)
        h.font = Font(bold=True, color="FFFFFF")
        h.fill = PatternFill("solid", fgColor="00517A")
        h.alignment = Alignment(vertical="center", wrap_text=True)
    anchos = [8, 10, 12, 7, 90, 11, 11, 18, 30, 13, 9, 26, 45]
    for i, a in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = a
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    info = wb.create_sheet("Acerca de")
    for linea in [
        ["Índice del repositorio LEX de Contraloría Universitaria USACH"],
        ["Fuente oficial", BASE],
        ["Generado el", dt.datetime.now().strftime("%d-%m-%Y %H:%M")],
        ["Registros", len(filas)],
        ["Año filtrado", str(anio) if anio else "Todos"],
        ["Origen «Índice LEX»", "Ficha publicada en el buscador oficial."],
        ["Origen «Barrido de números»", "PDF publicado en el servidor que no figura en el buscador; verificar vigencia."],
        ["Alcance", "Solo metadatos (tipo, número, fecha, resumen, enlaces). No se copia el contenido de los documentos."],
    ]:
        info.append(linea)
    info.column_dimensions["A"].width = 30
    info.column_dimensions["B"].width = 100
    wb.save(ruta)
    print(f"Excel: {ruta} ({len(filas)} registros)")


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--modo", choices=["indice", "barrido", "capitulos", "drive", "verificar", "excel"], default="indice")
    p.add_argument("--drive", default="", help="ID de carpeta(s) pública(s) de Drive del Archivo DPC (o variable DRIVE_FOLDER_ID)")
    p.add_argument("--tipo", default="", help="Filtro de tipo en modo índice: RES, DEC, CIR, LEY, DFL (vacío = todos)")
    p.add_argument("--anio", type=int, help="Año (filtro en modo índice; obligatorio en barrido)")
    p.add_argument("--desde", type=int, default=1)
    p.add_argument("--hasta", type=int, default=10000)
    p.add_argument("--pausa", type=float, default=1.0, help="Segundos entre consultas (por defecto 1)")
    p.add_argument("--max-paginas", type=int, default=0)
    p.add_argument("--sin-detalle", action="store_true", help="No abrir cada ficha (más rápido, sin enlace al PDF)")
    p.add_argument("--leer-pdf", action="store_true", help="En barrido, leer título y fecha del PDF")
    a = p.parse_args()
    base = cargar()
    if a.modo == "indice":
        print(f"Nuevas fichas: {modo_indice(base, a)}")
    elif a.modo == "barrido":
        if not a.anio:
            p.error("--anio es obligatorio en modo barrido")
        print(f"PDF no indexados encontrados: {modo_barrido(base, a)}")
    elif a.modo == "drive":
        print(f"Archivo DPC: {modo_drive(base, a)}")
    elif a.modo == "verificar":
        print(f"Enlaces caídos: {modo_verificar(base, a)}")
    elif a.modo == "capitulos":
        print(f"Documentos con capítulo: {modo_capitulos(base, a)}")
    guardar(base)
    exportar_excel(base)
    exportar_portal(base)
    if a.anio:
        exportar_excel(base, a.anio, os.path.join("salida", f"LEX_USACH_{a.anio}.xlsx"))


if __name__ == "__main__":
    main()
