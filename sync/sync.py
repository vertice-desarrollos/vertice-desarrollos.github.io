#!/usr/bin/env python3
"""Sincroniza el inventario cifrado de los cotizadores desde el Control de Ventas (Excel en Dropbox).

Configuración pública: sync/proyectos.json. Secretos (contraseña del cotizador y enlace de Dropbox de cada
proyecto): variable de entorno SYNC_SECRETOS con JSON {"vadara": {"clave": "...", "url": "..."}, ...}.
Si un proyecto no pasa las validaciones no se publica nada de ese proyecto y el proceso termina con error.
"""
import base64, collections, datetime, hashlib, io, json, os, sys, urllib.request, warnings
import openpyxl
from openpyxl.utils import column_index_from_string as col
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

warnings.filterwarnings("ignore")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(AQUI)
ESTADOS = {"dis": "Disponible", "res": "Reservado", "ven": "Vendido", "blo": "Bloqueado"}
REPUBLICAR_MIN = 0    # 0 = publicar en cada corrida, para que la hora de sincronización sea la de la última lectura del Control de Ventas


class Fallo(Exception):
    pass


def numero(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def descargar(url, que="un Excel"):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (cotizador-sync)"})
    with urllib.request.urlopen(req, timeout=180) as r:
        datos = r.read()
    if datos[:2] != b"PK":
        raise Fallo(f"Dropbox no devolvió {que} (¿el enlace dejó de ser público o pide iniciar sesión?)")
    return datos


def convertir_planta(datos, salida):
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    im = Image.open(io.BytesIO(datos))
    im.draft("RGB", (3000, 3000))
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        im.thumbnail((1500, 1500))
        fondo = Image.new("RGB", im.size, (255, 255, 255))
        fondo.paste(im, mask=im.split()[3])
        im = fondo
    else:
        im = im.convert("RGB")
        im.thumbnail((1500, 1500))
    im.save(salida, "JPEG", quality=80, optimize=True)
    return 1


def sincronizar_plantas(nombre, cfg, zip_bytes=None):
    """Baja la carpeta de plantas del proyecto (enlace público de Dropbox, como zip), reduce cada imagen y la deja en
    datos/plantas/<proyecto>/<tipo>.jpg. El nombre de cada archivo de la carpeta es el tipo de apartamento (B1.png, A-45.jpg)."""
    import zipfile
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    import tempfile
    if zip_bytes is None:
        # Se descarga a disco (no a memoria): hay carpetas con imágenes de más de 100 MB cada una.
        tmp = tempfile.NamedTemporaryFile(suffix=".zip", delete=False)
        req = urllib.request.Request(cfg["PLANTAS_URL"], headers={"User-Agent": "Mozilla/5.0 (cotizador-sync)"})
        with urllib.request.urlopen(req, timeout=300) as r:
            while True:
                bloque = r.read(1024 * 1024)
                if not bloque:
                    break
                tmp.write(bloque)
        tmp.close()
        with open(tmp.name, "rb") as fh:
            if fh.read(2) != b"PK":
                raise Fallo("Dropbox no devolvió la carpeta de plantas (¿el enlace dejó de ser público?)")
        fuente_zip = tmp.name
    else:
        fuente_zip = io.BytesIO(zip_bytes)
    destino = os.path.join(RAIZ, "datos", "plantas", nombre)
    os.makedirs(destino, exist_ok=True)
    ruta_indice = os.path.join(destino, "indice.json")
    try:
        indice = json.load(open(ruta_indice, encoding="utf-8"))
    except Exception:
        indice = {}
    nuevas = {}
    with zipfile.ZipFile(fuente_zip) as z:
        for info in z.infolist():
            ruta = info.filename.strip("/")
            base = os.path.basename(ruta)
            tipo, ext = os.path.splitext(base)
            if info.is_dir() or ruta.count("/") > 1 or base.startswith(".") or ext.lower() not in (".png", ".jpg", ".jpeg", ".webp"):
                continue
            tipo = tipo.strip()
            if not tipo or any(ch in tipo for ch in '\\/:*?"<>|') or len(tipo) > 40:
                continue
            if info.file_size > 300 * 1024 * 1024:
                raise Fallo(f"la planta {base} pesa demasiado (más de 300 MB)")
            # La huella sale del CRC y el tamaño que ya trae el zip, sin leer la imagen.
            nuevas[tipo] = (f"{info.CRC:08x}{info.file_size:x}", info)
        if not nuevas:
            raise Fallo("la carpeta de plantas no trae imágenes (png, jpg o webp)")
        cambios = 0
        for tipo, (huella, info) in nuevas.items():
            salida = os.path.join(destino, tipo + ".jpg")
            if indice.get(tipo) == huella and os.path.exists(salida):
                continue
            cambios += convertir_planta(z.read(info), salida)
    for tipo in list(indice):
        if tipo not in nuevas:
            try:
                os.remove(os.path.join(destino, tipo + ".jpg"))
            except OSError:
                pass
            cambios += 1
    json.dump({t: h for t, (h, _) in sorted(nuevas.items())}, open(ruta_indice, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return len(nuevas), cambios


def parqueos_nuevo(P, hab, parq):
    """Precio nuevo de parqueos: los del mínimo (2 con 2+ habitaciones, 1 con 1) a un precio y los extra a otro."""
    if "precioParqueoNuevo" not in P:
        return None
    minimo = 2 if hab >= 2 else 1
    return min(parq, minimo) * P["precioParqueoNuevo"] + max(parq - minimo, 0) * P["precioParqueoExtra"]


def precio_formula(P, m2, total, parq, bodA, parqueos=None):
    parqueos = parq * P["precioParqueo"] if parqueos is None else parqueos
    base = (m2 * total + parqueos + bodA * P["precioBodegaM2"]) * (1 + P["honorarios"])
    if P.get("aumentoAntesDeImpuestos"):
        base += P["aumentoDescuento"]
    iva = base * P["porcionIVA"] * P["iva"]
    timbre = base * P["porcionTimbre"] * P["timbre"]
    return iva, timbre, base + iva + timbre + (0 if P.get("aumentoAntesDeImpuestos") else P["aumentoDescuento"])


def m2_matriz(P, nivel, vista):
    ex = P["precioM2"] * (1 + P["incNivel"]) ** (nivel - P["niveles"][0])
    if P.get("surSobreNorte") and vista == "Sur":
        return ex * (1 + P["vistas"].get("Norte", 0)) * (1 + P["vistas"].get("Sur", 0))
    return ex * (1 + P["vistas"].get(vista, 0))


def leer(cfg, wb, pestana=None, tablero="Tablero de Control"):
    P, C = cfg["P"], cfg["COLS"]
    pestana = pestana or cfg["PESTANA"]
    if tablero not in wb.sheetnames:
        raise Fallo("no encuentro la hoja Tablero de Control")
    tb = wb[tablero]
    for nombre, valor in cfg["TABLERO"]:
        ok = False
        for fila in tb.iter_rows(min_row=1, max_row=80, values_only=True):
            celdas = [x for x in fila if x is not None]
            for k, x in enumerate(celdas[:-1]):
                if isinstance(x, str) and x.strip() == nombre:
                    v = numero(celdas[k + 1])
                    if v is not None and abs(v - valor) < 1e-9:
                        ok = True
        if not ok:
            raise Fallo(f"el parámetro '{nombre}' del Tablero de Control ya no vale {valor}")
    if pestana not in wb.sheetnames:
        raise Fallo(f"no encuentro la pestaña '{pestana}' (pestañas: {', '.join(wb.sheetnames)})")
    ws = wb[pestana]

    def g(fila, letra):
        return fila[col(letra) - 1] if col(letra) <= len(fila) else None

    unidades, calculadas, base_tipo, por_apto, raros = [], [], {}, {}, []
    for fila in ws.iter_rows(min_row=1, max_row=600, values_only=True):
        estado = g(fila, C["estado"])
        apto = g(fila, C["apto"])
        if not isinstance(estado, str) or estado.strip()[:3].lower() not in ESTADOS or apto is None:
            if apto is not None and numero(g(fila, C["int"])) is not None and numero(g(fila, C["nivel"])) is not None:
                raros.append(f"{apto} (estado: {estado!r})")
            continue
        estado = ESTADOS[estado.strip()[:3].lower()]
        apto = str(int(apto)) if isinstance(apto, float) and apto.is_integer() else str(apto).strip()
        if numero(g(fila, C["int"])) is None:
            continue
        nivel = int(numero(g(fila, C["nivel"])) or 0)
        tipo, vista = str(g(fila, C["tipo"])).strip(), str(g(fila, C["vista"])).strip()
        n = lambda letra: numero(g(fila, letra)) or 0.0
        inte = n(C["int"]); total = n(C["total"]); bodA = n(C["bodA"])
        balc = sum(n(x) for x in C["balc"]); terr = sum(n(x) for x in C["terr"]); adic = sum(n(x) for x in C["adic"])
        hab, parq, bod = int(n(C["hab"])), int(n(C["parq"])), int(n(C["bod"]))
        if abs(inte + balc + terr + adic - total) > 0.03:
            raise Fallo(f"las áreas del apartamento {apto} no suman el área total")
        m2 = numero(g(fila, C["m2"]))
        if m2 is None or m2 <= 0:
            raise Fallo(f"la fila del apartamento {apto} no trae precio por m2")
        precio, iva, timbre = numero(g(fila, C["precio"])), numero(g(fila, C["iva"])), numero(g(fila, C["timbre"]))
        # Cada fila lleva el precio de parqueo vigente cuando se vendió: el nuevo en las disponibles, el anterior o el nuevo en las demás.
        nuevo = parqueos_nuevo(P, hab, parq)
        fi, ft, fp = precio_formula(P, m2, total, parq, bodA, nuevo if estado == "Disponible" else None)
        if nuevo is not None and precio is not None and abs(precio - fp) > 1.0:
            alt = precio_formula(P, m2, total, parq, bodA, None if estado == "Disponible" else nuevo)
            if abs(precio - alt[2]) <= 1.0:
                fi, ft, fp = alt
        if precio is None or iva is None or timbre is None:
            iva, timbre, precio = fi, ft, fp
            calculadas.append(apto)
        elif abs(precio - fp) > 1.0:
            raise Fallo(f"el precio del apartamento {apto} no cuadra con la fórmula (Excel {precio:,.2f}, fórmula {fp:,.2f})")
        if precio < 50000:
            raise Fallo(f"precio fuera de rango en el apartamento {apto}")
        parqA = numero(g(fila, C["parqA"]))
        parqA = parq * P["areaParqueo"] if parqA is None else parqA
        base_tipo.setdefault((tipo, nivel), (m2, vista))
        por_apto[apto] = {"tipo": tipo, "m2": m2, "vista": vista}
        unidades.append({"apto": apto, "nivel": nivel, "estado": estado, "tipo": tipo, "vista": vista, "int": round(inte, 2), "balc": round(balc, 2),
                         "terr": round(terr, 2), "adic": round(adic, 2), "total": round(total, 2), "bodA": round(bodA, 2), "hab": hab, "parq": parq, "bod": bod,
                         "parqA": round(parqA, 2), "iva": round(iva, 2), "timbre": round(timbre, 2), "precio": round(precio, 2)})
    ids = [u["apto"] + "|" + u["tipo"] for u in unidades]
    if len(ids) != len(set(ids)):
        raise Fallo("hay apartamentos repetidos")
    if len(unidades) != cfg["UNIDADES_ESPERADAS"]:
        f = Fallo(f"esperaba {cfg['UNIDADES_ESPERADAS']} unidades y leí {len(unidades)}" + (" · filas con estado no reconocido: " + ", ".join(raros[:10]) if raros else ""))
        f.leidos = [u["apto"] for u in unidades]
        raise f
    cuenta = collections.Counter(u["estado"] for u in unidades)
    if cuenta["Disponible"] == 0:
        raise Fallo("cero unidades disponibles")
    estado_apto = {u["apto"]: u["estado"] for u in unidades}
    for esp in cfg.get("ESPECIALES", []):
        for nivel in P["niveles"]:
            if esp.get("base_pos"):
                # El precio por m2 y la vista salen de la unidad real que está en esa posición del nivel.
                ref = por_apto.get(str(nivel) + esp["base_pos"])
                if not ref or any(por_apto.get(str(nivel) + p, {}).get("tipo") != t for p, t in esp.get("tipos_requeridos", {}).items()):
                    continue
            elif (esp["base"], nivel) not in base_tipo:
                continue
            # Solo se ofrece si todas las unidades reales que ocupa en ese nivel siguen disponibles.
            if esp.get("posiciones") and not all(estado_apto.get(str(nivel) + pos) == "Disponible" for pos in esp["posiciones"]):
                continue
            m2, vista = (ref["m2"], ref["vista"]) if esp.get("base_pos") else base_tipo[(esp["base"], nivel)]
            total = esp["int"] + esp["balc"]
            iva, timbre, precio = precio_formula(P, m2, total, esp["parq"], esp["bodA"], parqueos_nuevo(P, esp["hab"], esp["parq"]))
            unidades.append({"apto": "Nivel " + str(nivel), "nivel": nivel, "estado": "Disponible", "tipo": esp["tipo"], "vista": vista, "especial": True,
                             "int": esp["int"], "balc": esp["balc"], "terr": 0, "adic": 0, "total": round(total, 2), "bodA": esp["bodA"], "hab": esp["hab"],
                             "parq": esp["parq"], "bod": esp["bod"], "parqA": esp["parq"] * P["areaParqueo"], "iva": round(iva, 2), "timbre": round(timbre, 2),
                             "precio": round(precio, 2)})
    return unidades, cuenta, calculadas


def llave(clave, cfg):
    return hashlib.pbkdf2_hmac("sha256", clave.encode("utf-8"), base64.b64decode(cfg["SAL"]), cfg["ITER"], 32)


def publicar(nombre, cfg, clave, unidades):
    ruta = os.path.join(RAIZ, "datos", nombre + ".enc.json")
    k = llave(clave, cfg)
    ahora = datetime.datetime.now(datetime.timezone.utc)
    if os.path.exists(ruta):
        try:
            env = json.load(open(ruta, encoding="utf-8"))
            if env.get("sal") == cfg["SAL"] and env.get("iter") == cfg["ITER"]:
                viejo = json.loads(AESGCM(k).decrypt(base64.b64decode(env["iv"]), base64.b64decode(env["ct"]), None).decode("utf-8"))
                edad = (ahora - datetime.datetime.strptime(viejo["sincronizado"], "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=datetime.timezone.utc)).total_seconds() / 60
                if viejo["unidades"] == unidades and viejo["parametros"] == cfg["P"] and edad < REPUBLICAR_MIN:
                    return "sin cambios"
        except Exception:
            pass   # contraseña o formato distinto: se vuelve a publicar
    inv = {"proyecto": cfg["PROYECTO"], "fuente": cfg["FUENTE"] + ' · pestaña "' + cfg["PESTANA"] + '"', "fuenteModificada": "",
           "sincronizado": ahora.strftime("%Y-%m-%dT%H:%M:%SZ"), "parametros": cfg["P"], "unidades": unidades}
    plano = json.dumps(inv, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    iv = os.urandom(12)
    ct = AESGCM(k).encrypt(iv, plano, None)
    if AESGCM(k).decrypt(iv, ct, None) != plano:
        raise Fallo("la verificación del cifrado falló")
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    json.dump({"v": 1, "kdf": "PBKDF2-SHA256", "cifrado": "AES-256-GCM", "iter": cfg["ITER"], "sal": cfg["SAL"],
               "iv": base64.b64encode(iv).decode(), "ct": base64.b64encode(ct).decode()}, open(ruta, "w", encoding="utf-8"))
    return "publicado"


def main():
    cfgs = json.load(open(os.path.join(AQUI, "proyectos.json"), encoding="utf-8"))
    try:
        secretos = json.loads(os.environ["SYNC_SECRETOS"])
    except Exception:
        sys.exit("ERROR: falta el secreto SYNC_SECRETOS o no es JSON válido")
    fallos = 0
    ruta_estado = os.path.join(RAIZ, "datos", "estado.json")
    try:
        estado_pub = json.load(open(ruta_estado, encoding="utf-8"))
    except Exception:
        estado_pub = {}
    # Panel de reportería de ventas (reporte.py): se arma con las mismas lecturas; un fallo ahí nunca detiene los cotizadores.
    rep = {"filas": [], "alertas": [], "fuentes": [], "error": None}
    try:
        import reporte
    except Exception as e:
        reporte = None
        rep["error"] = f"no se pudo cargar reporte.py: {type(e).__name__}: {e}"
    for nombre, cfg in cfgs.items():
        try:
            s = secretos[nombre]
            wb = openpyxl.load_workbook(io.BytesIO(descargar(s["url"])), data_only=True, read_only=True)
            unidades, cuenta, calculadas = leer(cfg, wb)
            estado = publicar(nombre, cfg, s["clave"], unidades)
            # Dato público (sin precios ni unidades): hora de la última lectura correcta del Control de Ventas.
            estado_pub[nombre] = {"actualizado": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")}
            print(f"OK {cfg['PROYECTO']}: {dict(cuenta)} · {estado}" + (f" · precio por fórmula: {', '.join(calculadas)}" if calculadas else ""))
            if reporte and not rep["error"]:
                try:
                    filas, alertas = reporte.leer_ventas(cfg, wb, unidades)
                    rep["filas"] += filas; rep["alertas"] += alertas
                    rep["fuentes"].append(cfg["FUENTE"] + ' · pestaña "' + cfg["PESTANA"] + '"')
                except Exception as e:
                    rep["error"] = f"{cfg['PROYECTO']}: {type(e).__name__}: {e}"
        except Fallo as e:
            fallos += 1
            extra = ""
            try:   # compara con el último inventario publicado para nombrar los apartamentos que cambiaron
                env = json.load(open(os.path.join(RAIZ, "datos", nombre + ".enc.json"), encoding="utf-8"))
                viejo = json.loads(AESGCM(llave(secretos[nombre]["clave"], cfg)).decrypt(base64.b64decode(env["iv"]), base64.b64decode(env["ct"]), None).decode("utf-8"))
                antes = [u["apto"] for u in viejo["unidades"] if not u.get("especial")]
                faltan = [a for a in antes if a not in e.leidos]; nuevos = [a for a in e.leidos if a not in antes]
                extra = (" · ya no aparecen: " + ", ".join(faltan[:10]) if faltan else "") + (" · nuevos: " + ", ".join(nuevos[:10]) if nuevos else "")
            except Exception:
                pass
            print(f"::error::Cotizador {cfg['PROYECTO']} NO se sincronizó: {e}{extra}")
            rep["error"] = rep["error"] or f"{cfg['PROYECTO']} no se sincronizó"
        except Exception as e:
            fallos += 1
            print(f"::error::Cotizador {cfg['PROYECTO']} NO se sincronizó: {type(e).__name__}: {e}")
            rep["error"] = rep["error"] or f"{cfg['PROYECTO']} no se sincronizó"
    # El reporte se publica solo si los tres proyectos se leyeron bien; si no, conserva el último publicado.
    try:
        if rep["error"]:
            raise Fallo(rep["error"])
        n = reporte.publicar(RAIZ, AQUI, rep["filas"], rep["alertas"], rep["fuentes"], [])
        estado_pub["reporte"] = {"actualizado": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")}
        print(f"OK Reporte de ventas: {n} unidades · {len(rep['alertas'])} observaciones")
    except Exception as e:
        estado_pub["reporte"] = dict(estado_pub.get("reporte") or {}, error=f"{type(e).__name__}: {e}"[:300])
        print(f"::warning::Reporte de ventas NO se actualizó: {e}")
    json.dump(estado_pub, open(ruta_estado, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    if os.environ.get("PLANTAS") == "1":
        for nombre, cfg in cfgs.items():
            if not cfg.get("PLANTAS_URL"):
                continue
            hora = cfg.get("PLANTAS_SOLO_HORA_UTC")
            if hora is not None and os.environ.get("MANUAL") != "1" and datetime.datetime.now(datetime.timezone.utc).hour != hora:
                continue
            try:
                total, cambios = sincronizar_plantas(nombre, cfg)
                print(f"OK plantas {cfg['PROYECTO']}: {total} en la carpeta · {cambios} actualizadas")
            except Fallo as e:
                fallos += 1
                print(f"::error::Plantas de {cfg['PROYECTO']} NO se actualizaron: {e}")
            except Exception as e:
                fallos += 1
                print(f"::error::Plantas de {cfg['PROYECTO']} NO se actualizaron: {type(e).__name__}: {e}")
    sys.exit(1 if fallos else 0)


if __name__ == "__main__":
    main()
