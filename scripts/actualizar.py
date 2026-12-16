"""Mapa de obras CABA · ABELSON
Uso:
  python scripts/actualizar.py revisar   -> descarga, compara y, si hay cambios, actualiza data/ y deja el mail pendiente
  python scripts/actualizar.py enviar    -> envía los mails pendientes
  python scripts/actualizar.py inicial ARCHIVO.xlsx -> arma la base inicial desde un archivo local (sin mail)
"""
import hashlib, html, io, json, math, os, re, shutil, smtplib, sys, unicodedata as U
from datetime import datetime, timezone, timedelta
from email.message import EmailMessage
from pathlib import Path
import numpy as np, pandas as pd, pyproj, requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

RAIZ = Path(__file__).resolve().parents[1]
DATA = RAIZ / "data"
PEND = DATA / "pendientes"
HOY = datetime.now(timezone(timedelta(hours=-3)))
PORTAL = os.getenv("PORTAL", "https://data.buenosaires.gob.ar")
API = f"{PORTAL}/api/3/action/package_show?id=obras-iniciadas"
URL_FIJA = f"{PORTAL}/dataset/obras-iniciadas/resource/f03c89f9-d06d-4139-b136-654cf5cd4676/download"
ANIO_MIN = 2026
CAIDA_MAX = 0.10
DESTINO = os.getenv("MAIL_DESTINO", "").strip()
LOCALES = [
    ["Casa Central Gaona", "Av. Gaona 3334", None, None],
    ["Alberdi (Floresta)", "Av. J. B. Alberdi 3554", None, None],
    ["Devoto", "Av. Francisco Beiró 4265", None, None],
]
COLUMNAS = ["periodo","fecha_inicio_obra","calle","callenro","barrios","tipo_obra","destino","metrosaconstruir",
            "estado","estadotramite","profesional","exp_dgroc","comuna","long","lat"]

def descargar():
    urls = []
    try:
        r = requests.get(API, timeout=60); r.raise_for_status()
        for x in r.json()["result"]["resources"]:
            n = (x.get("name") or "").lower()
            if "obras iniciadas" in n and "acumulado" not in n and "hist" not in n and (x.get("format") or "").lower() == "xlsx":
                urls.append(x["url"])
    except Exception as e:
        print("La API del portal no respondió, pruebo el enlace fijo:", e)
    error = None
    for u in urls + [URL_FIJA]:
        for _ in range(3):
            try:
                r = requests.get(u, timeout=180); r.raise_for_status()
                if not r.content.startswith(b"PK"):
                    raise ValueError("la respuesta no es un archivo Excel")
                return r.content
            except Exception as e:
                error = e
    raise RuntimeError(f"No se pudo descargar la base del GCBA: {error}")

def txt(v):
    if v is None or (not isinstance(v, str) and pd.isna(v)): return ""
    return " ".join(str(v).split())

def norm(t):
    t = "".join(c for c in U.normalize("NFD", txt(t).upper()) if not U.combining(c))
    return t.strip(" .")

def categoria(t):
    if "OBRA NUEVA" in t: return "Obra nueva"
    if t.startswith("DEMOLICION"): return "Demolición"
    return "Ampliación o modificación"

def procesar(origen):
    d = pd.read_excel(origen, dtype=str)
    faltan = [c for c in COLUMNAS if c not in d.columns]
    if faltan: raise RuntimeError(f"El GCBA cambió las columnas del archivo. Faltan: {', '.join(faltan)}")
    T = pyproj.Transformer.from_crs("+proj=tmerc +lat_0=-34.6297166 +lon_0=-58.4627 +k=0.999998 +x_0=100000 +y_0=100000 +ellps=intl +towgs84=-148,136,90,0,0,0,0 +units=m", "EPSG:4326", always_xy=True)
    x = pd.to_numeric(d.long, errors="coerce"); y = pd.to_numeric(d.lat, errors="coerce")
    lo, la = T.transform(x.values, y.values)
    ok = np.isfinite(lo) & np.isfinite(la) & (la > -35) & (la < -34) & (lo > -59) & (lo < -58)
    d["LAT"] = np.where(ok, np.round(la, 6), np.nan); d["LON"] = np.where(ok, np.round(lo, 6), np.nan)
    lab = d.barrios.notna() & (d.barrios != "(Sin Especificar)") & ok
    L = np.c_[x[lab], y[lab]]; B = d.barrios[lab].values
    def vecino(px, py):
        if len(L) < 7: return "Sin dato"
        dd = (L[:,0]-px)**2 + (L[:,1]-py)**2
        v, c = np.unique(B[np.argpartition(dd, 6)[:7]], return_counts=True); return str(v[c.argmax()])
    per = pd.to_numeric(d.periodo, errors="coerce")
    s = d[per >= ANIO_MIN].copy()
    f = pd.to_datetime(s.fecha_inicio_obra, errors="coerce")
    dexp = s.exp_dgroc.duplicated(keep=False) & s.exp_dgroc.notna()
    ddir = s.duplicated(["calle","callenro"], keep=False)
    filas = []
    for i, r in s.iterrows():
        g = bool(np.isfinite(r.LAT)); obs = []
        b = txt(r.barrios)
        if b in ("", "(Sin Especificar)"):
            if g: b = vecino(x[i], y[i]); obs.append("Barrio estimado por coordenadas")
            else: b = "Sin dato"
        fecha = f[i].strftime("%Y-%m-%d") if pd.notna(f[i]) else ""
        if dexp[i]: obs.append("Expediente repetido")
        if ddir[i]: obs.append("Dirección repetida")
        if fecha > HOY.strftime("%Y-%m-%d"): obs.append("Fecha de inicio futura")
        if not g: obs.append("Sin coordenadas")
        m = txt(r.metrosaconstruir)
        try: m2 = float(m.replace(".", "").replace(",", ".")) if m else None
        except ValueError: m2 = None
        if m2 is not None and not math.isfinite(m2): m2 = None
        nro = re.sub(r"\.0$", "", txt(r.callenro))
        c = txt(r.comuna); c = re.sub(r"\D", "", c.split(".")[0])
        tipo = norm(r.tipo_obra)
        base = "|".join([txt(r.exp_dgroc), txt(r.calle), nro, tipo, fecha])
        filas.append(dict(base=base, anio=int(per[i]), fecha=fecha, direccion=f"{txt(r.calle)} {nro}".strip(), barrio=b, comuna=c,
            categoria=categoria(tipo), tipo=tipo, destino=txt(r.destino), m2=m2, estado=txt(r.estado),
            etapa=txt(r.estadotramite) or "Sin dato", profesional=txt(r.profesional),
            lat=float(r.LAT) if g else None, lon=float(r.LON) if g else None, obs="; ".join(obs)))
    filas.sort(key=lambda o: (o["base"], o["etapa"], o["estado"], o["m2"] or 0, o["profesional"]))
    cuenta = {}
    for o in filas:
        b = o.pop("base"); cuenta[b] = cuenta.get(b, 0) + 1
        o["id"] = hashlib.sha1(f"{b}|{cuenta[b]}".encode()).hexdigest()[:16]
    filas.sort(key=lambda o: (o["fecha"], o["id"]))
    return filas

# Barrio estimado y observaciones se recalculan solos: no cuentan como variación.
CAMPOS = ["anio","fecha","direccion","comuna","tipo","destino","m2","estado","etapa","profesional","lat","lon"]

def comparar(antes, ahora):
    A = {o["id"]: o for o in antes}; N = {o["id"]: o for o in ahora}
    nuevas = [o for k, o in N.items() if k not in A]
    bajas = [o for k, o in A.items() if k not in N]
    cambios, otros = [], []
    for k in A.keys() & N.keys():
        a, n = A[k], N[k]
        if a["etapa"] != n["etapa"] or a["estado"] != n["estado"]: cambios.append((a, n))
        elif any(a.get(c) != n.get(c) for c in CAMPOS): otros.append((a, n))
    cambios.sort(key=lambda p: p[1]["direccion"]); otros.sort(key=lambda p: p[1]["direccion"])
    nuevas.sort(key=lambda o: -(o["m2"] or 0))
    return nuevas, cambios, bajas, otros

def locales():
    return json.loads((DATA / "locales.json").read_text(encoding="utf-8"))

def cerca(filas, l, km=2):
    p = math.pi / 180; n = 0
    for o in filas:
        if o["lat"] is None: continue
        a, b, c, e = o["lat"], o["lon"], l[2], l[3]
        h = math.sin((c-a)*p/2)**2 + math.cos(a*p)*math.cos(c*p)*math.sin((e-b)*p/2)**2
        n += 12742 * math.asin(math.sqrt(h)) <= km
    return n

def maps(o): return f"https://www.google.com/maps?q={o['lat']},{o['lon']}" if o["lat"] is not None else ""
def num(v): return "s/d" if v is None else f"{v:,.0f}".replace(",", ".")

def hoja(wb, nombre, encabezados, filas, anchos):
    ws = wb.create_sheet(nombre)
    ws.append(encabezados)
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10); c.fill = PatternFill("solid", fgColor="000437"); c.alignment = Alignment(horizontal="center")
    for f in filas:
        ws.append(f)
        for c in ws[ws.max_row]:
            c.font = Font(name="Arial", size=10)
            if isinstance(c.value, str) and c.value.startswith("="): c.data_type = "s"
    for i, w in enumerate(anchos): ws.column_dimensions[chr(65+i)].width = w
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    return ws

ENC = ["Año","Fecha inicio","Dirección","Barrio","Comuna","Categoría","Tipo de obra","Destino","m²","Estado","Etapa de obra","Profesional","Google Maps","Observaciones"]
ANCHO = [7,12,34,19,8,25,48,22,11,20,34,34,48,48]
def fila(o):
    fe = "/".join(reversed(o["fecha"].split("-"))) if o["fecha"] else ""
    return [o["anio"],fe,o["direccion"],o["barrio"],o["comuna"],o["categoria"],o["tipo"],o["destino"],o["m2"],o["estado"],o["etapa"],o["profesional"],maps(o),o["obs"]]

def excel_base(filas, destino):
    wb = Workbook(); wb.remove(wb.active)
    cats = ["Obra nueva","Ampliación o modificación","Demolición"]; res = []
    for b in sorted({o["barrio"] for o in filas}):
        g = [o for o in filas if o["barrio"] == b]
        res.append([b] + [sum(o["categoria"] == c for o in g) for c in cats] + [len(g), round(sum(o["m2"] or 0 for o in g))])
    res.sort(key=lambda r: -r[4])
    res.append(["TOTAL"] + [sum(r[i] for r in res) for i in range(1, 6)])
    hoja(wb, "Resumen", ["Barrio"] + cats + ["Total obras","Total m²"], res, [27,14,25,14,13,13])
    hoja(wb, "Obras", ENC, [fila(o) for o in filas], ANCHO)
    wb.save(destino)

def excel_variaciones(nuevas, cambios, bajas, otros, destino):
    wb = Workbook(); wb.remove(wb.active)
    hoja(wb, "Obras nuevas", ENC, [fila(o) for o in nuevas], ANCHO)
    hoja(wb, "Cambios de etapa o estado", ["Dirección","Barrio","Categoría","m²","Etapa anterior","Etapa nueva","Estado anterior","Estado nuevo","Profesional","Google Maps"],
         [[n["direccion"],n["barrio"],n["categoria"],n["m2"],a["etapa"],n["etapa"],a["estado"],n["estado"],n["profesional"],maps(n)] for a, n in cambios], [34,19,25,11,34,34,20,20,34,48])
    hoja(wb, "Dadas de baja", ENC, [fila(o) for o in bajas], ANCHO)
    det = []
    for a, n in otros:
        for c in CAMPOS:
            if a.get(c) != n.get(c): det.append([n["direccion"], c, str(a.get(c) if a.get(c) is not None else ""), str(n.get(c) if n.get(c) is not None else "")])
    hoja(wb, "Otras correcciones", ["Dirección","Campo","Antes","Ahora"], det, [34,16,45,45])
    wb.save(destino)

def html_mail(antes, ahora, nuevas, cambios, bajas, otros, sitio):
    E = lambda s: html.escape(str(s))
    td = 'style="padding:6px 8px;border-bottom:1px solid #e5e6ec;font-size:12px;vertical-align:top"'
    th = 'style="padding:6px 8px;background:#000437;color:#fff;font-size:12px;text-align:left"'
    def tabla(cab, filas):
        return '<table cellspacing="0" style="border-collapse:collapse;width:100%"><tr>' + "".join(f"<th {th}>{c}</th>" for c in cab) + "</tr>" + "".join("<tr>" + "".join(f"<td {td}>{c}</td>" for c in f) + "</tr>" for f in filas) + "</table>"
    def link(o): return f'<a href="{maps(o)}" style="color:#E0592A">Ver</a>' if maps(o) else "-"
    h = lambda t: f'<h3 style="color:#E0592A;margin:24px 0 8px">{t}</h3>'
    m2 = lambda fs: num(sum(o["m2"] or 0 for o in fs))
    out = ['<div style="font-family:Arial,sans-serif;color:#000437;max-width:860px">',
      '<div style="border-bottom:3px solid #E0592A;padding-bottom:8px"><b style="letter-spacing:3px">ABELSON</b> · Obras iniciadas en CABA</div>',
      f"<p>El GCBA actualizó la base de datos. Revisión del {HOY:%d/%m/%Y}.</p>"]
    grandes = [o for o in nuevas if (o["m2"] or 0) > 1000 and o["categoria"] == "Obra nueva"]
    if grandes:
        out.append('<div style="background:#fbe3d9;border-left:5px solid #E0592A;padding:10px 12px"><b>' + f"{len(grandes)} obra(s) nueva(s) de más de 1.000 m²</b><br>" +
          "<br>".join(f'{E(o["direccion"])} ({E(o["barrio"])}) · {num(o["m2"])} m² · {E(o["profesional"])} · {link(o)}' for o in grandes[:15]) + "</div>")
    out += [h("Totales"), tabla(["", "Antes", "Ahora"], [["Obras", num(len(antes)), num(len(ahora))], ["m² declarados", m2(antes), m2(ahora)],
      ["Obras nuevas detectadas", "", num(len(nuevas))], ["Cambios de etapa o estado", "", num(len(cambios))], ["Dadas de baja", "", num(len(bajas))], ["Otras correcciones", "", num(len(otros))]])]
    out += [h("A menos de 2 km de nuestros locales"), tabla(["Local", "Antes", "Ahora", "De las nuevas"], [[E(l[0]), cerca(antes, l), cerca(ahora, l), cerca(nuevas, l)] for l in locales()])]
    T = 40
    if nuevas:
        out += [h(f"Obras nuevas en la base ({len(nuevas)})"), tabla(["Dirección","Barrio","Tipo","m²","Profesional","Mapa"], [[E(o["direccion"]),E(o["barrio"]),E(o["tipo"]),num(o["m2"]),E(o["profesional"]),link(o)] for o in nuevas[:T]])]
        if len(nuevas) > T: out.append(f"<p>Y {len(nuevas)-T} más en el Excel adjunto.</p>")
    if cambios:
        out += [h(f"Cambios de etapa o estado ({len(cambios)})"), tabla(["Dirección","Barrio","Etapa","Estado"], [[E(n["direccion"]),E(n["barrio"]),
          E(a["etapa"]) + " → <b>" + E(n["etapa"]) + "</b>" if a["etapa"] != n["etapa"] else E(n["etapa"]),
          E(a["estado"]) + " → <b>" + E(n["estado"]) + "</b>" if a["estado"] != n["estado"] else E(n["estado"])] for a, n in cambios[:T]])]
        if len(cambios) > T: out.append(f"<p>Y {len(cambios)-T} más en el Excel adjunto.</p>")
    if bajas:
        out += [h(f"Obras dadas de baja ({len(bajas)})"), tabla(["Dirección","Barrio","Tipo"], [[E(o["direccion"]),E(o["barrio"]),E(o["tipo"])] for o in bajas[:T]])]
        out.append('<p style="font-size:11px;color:#666">Si el GCBA corrige la dirección, la fecha o el tipo de una obra, esa obra puede aparecer como baja y alta a la vez.</p>')
    if sitio: out.append(f'<p style="margin-top:26px"><a href="{sitio}" style="background:#E0592A;color:#fff;padding:10px 18px;border-radius:6px;text-decoration:none;font-weight:bold">Abrir el mapa</a></p>')
    out.append('<p style="font-size:11px;color:#666;margin-top:20px">Mail automático. Fuente: BA Data, Obras Iniciadas (AGC).</p></div>')
    return "".join(out)

def sitio():
    u = os.getenv("SITIO_URL", "")
    repo = os.getenv("GITHUB_REPOSITORY", "")
    if not u and "/" in repo:
        a, b = repo.split("/", 1); u = f"https://{a.lower()}.github.io/{b}/"
    return u

def pendiente(asunto, cuerpo, adjunto=None):
    PEND.mkdir(parents=True, exist_ok=True)
    k = HOY.strftime("%Y%m%d-%H%M%S")
    meta = {"asunto": asunto, "html": cuerpo}
    if adjunto:
        meta["adjunto"] = f"{k} Variaciones obras CABA {HOY:%d-%m-%Y}.xlsx"; adjunto(PEND / meta["adjunto"])
    (PEND / f"{k}.json").write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")

def guardar(filas):
    with open(DATA / "obras.json", "w", encoding="utf-8") as fh:
        fh.write("[\n" + ",\n".join(json.dumps(o, ensure_ascii=False, sort_keys=True) for o in filas) + "\n]\n")
    excel_base(filas, DATA / "Obras iniciadas CABA.xlsx")
    (DATA / "info.json").write_text(json.dumps({"actualizado": HOY.strftime("%d/%m/%Y")}), encoding="utf-8")

def avisar_error(msg):
    marca = DATA / "ultimo_error.txt"
    firma = f"{HOY:%Y-%m-%d} {msg}"
    if marca.exists() and marca.read_text(encoding="utf-8") == firma: return   # un aviso por día
    marca.write_text(firma, encoding="utf-8")
    pendiente(f"Obras CABA: falló la actualización - {HOY:%d/%m}",
      f'<div style="font-family:Arial"><p>La revisión automática del {HOY:%d/%m/%Y} no se pudo completar.</p><p><b>Motivo:</b> {html.escape(msg)}</p><p>No se modificó el mapa ni la base: sigue publicada la última versión correcta. Se vuelve a intentar en la próxima revisión.</p></div>')

def revisar():
    antes = json.loads((DATA / "obras.json").read_text(encoding="utf-8"))
    (DATA / "ultimo_chequeo.txt").write_text(HOY.strftime("%d/%m/%Y %H:%M") + " (hora Argentina)\n", encoding="utf-8")
    try:
        ahora = procesar(io.BytesIO(descargar()))
        anios = {o["anio"] for o in ahora}
        if not ahora: raise RuntimeError(f"El archivo descargado no tiene ninguna obra de {ANIO_MIN} en adelante.")
        for a in sorted(anios):
            v = sum(o["anio"] == a for o in antes); n = sum(o["anio"] == a for o in ahora)
            if v and n < v * (1 - CAIDA_MAX): raise RuntimeError(f"Las obras de {a} cayeron de {v} a {n} (más del {CAIDA_MAX:.0%}). Puede ser un archivo incompleto.")
        # Si el GCBA deja de incluir un año anterior, se conserva el que ya teníamos.
        ahora += [o for o in antes if o["anio"] not in anios]
        ahora.sort(key=lambda o: (o["fecha"], o["id"]))
    except Exception as e:
        print("ERROR:", e); avisar_error(str(e)); return
    (DATA / "ultimo_error.txt").unlink(missing_ok=True)
    nuevas, cambios, bajas, otros = comparar(antes, ahora)
    if not (nuevas or cambios or bajas or otros):
        print("Sin cambios."); return
    print(f"Cambios: {len(nuevas)} nuevas, {len(cambios)} de etapa/estado, {len(bajas)} bajas, {len(otros)} correcciones.")
    cuerpo = html_mail(antes, ahora, nuevas, cambios, bajas, otros, sitio())
    pendiente(f"Obras CABA: {len(nuevas)} obras nuevas, {len(cambios)} cambios de etapa - {HOY:%d/%m}", cuerpo,
              lambda p: excel_variaciones(nuevas, cambios, bajas, otros, p))
    guardar(ahora)

def enviar():
    lista = sorted(PEND.glob("*.json")) if PEND.exists() else []
    if not lista: print("No hay mails para enviar."); return
    user = os.environ.get("MAIL_USUARIO", "").strip(); clave = os.environ.get("MAIL_CLAVE", "").replace(" ", "").replace("\xa0", "")
    if not user or not clave or not DESTINO: sys.exit("Falta alguno de los secretos MAIL_USUARIO, MAIL_CLAVE o MAIL_DESTINO (ver paso de Secrets en la guía).")
    host = os.getenv("SMTP_HOST", "smtp.gmail.com"); port = int(os.getenv("SMTP_PORT", "465"))
    for j in lista:
        m = json.loads(j.read_text(encoding="utf-8"))
        e = EmailMessage(); e["Subject"] = m["asunto"]; e["From"] = user; e["To"] = DESTINO
        e.set_content("Este mail se ve en formato HTML."); e.add_alternative(m["html"], subtype="html")
        adj = PEND / m["adjunto"] if m.get("adjunto") else None
        if adj: e.add_attachment(adj.read_bytes(), maintype="application", subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=adj.name.split(" ", 1)[1])
        if os.getenv("SMTP_PRUEBA"):
            s = smtplib.SMTP(host, port, timeout=30)
        else:
            s = smtplib.SMTP_SSL(host, port, timeout=60); s.login(user, clave)
        with s: s.send_message(e)
        j.unlink()
        if adj: adj.unlink()
        print("Enviado:", m["asunto"])

if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else ""
    if cmd == "revisar": revisar()
    elif cmd == "enviar": enviar()
    elif cmd == "prueba": pendiente(f"Obras CABA: mail de prueba - {HOY:%d/%m}", '<div style="font-family:Arial;color:#000437"><p><b>Funciona.</b> Este es un mail de prueba del mapa de obras de CABA.</p><p>Cuando el GCBA actualice la base, vas a recibir acá el detalle de las variaciones.</p></div>')
    elif cmd == "inicial": guardar(procesar(sys.argv[2]))
    else: sys.exit(__doc__)
