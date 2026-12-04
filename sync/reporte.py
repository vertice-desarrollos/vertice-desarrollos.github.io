"""Datos del panel de reportería de ventas (sitio aparte, solo dirección).

Lee de la misma pestaña oficial de cada Control de Ventas las columnas de venta (asesor, fechas, precio de venta)
y publica datos/reporte.enc.json cifrado con la llave pública de sync/reporte.json. La llave privada está en
datos/reporte.llave.json, envuelta con la contraseña del panel; esa contraseña no se guarda en GitHub.
"""
import base64, collections, datetime, json, os, re, unicodedata
from openpyxl.utils import column_index_from_string as col
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ESTADOS = {"dis": "Disponible", "res": "Reservado", "ven": "Vendido", "blo": "Bloqueado"}
NOMBRES = {"MA.FERNANDA": "Ma. Fernanda", "MA. FERNANDA": "Ma. Fernanda", "STEVE BOBADILLA": "Steve", "VTC": "VTC"}


def _norm(x):
    x = unicodedata.normalize("NFKD", str(x)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", x).strip().upper()


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _fecha(v):
    """Devuelve (fecha ISO o None, texto original si no se pudo leer)."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, None
    if isinstance(v, datetime.datetime):
        return v.date().isoformat(), None
    if isinstance(v, datetime.date):
        return v.isoformat(), None
    if isinstance(v, str):
        m = re.match(r"^\s*(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})\s*$", v)
        if m:
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            y += 2000 if y < 100 else 0
            try:
                return datetime.date(y, mo, d).isoformat(), None   # texto escrito a mano: día/mes/año
            except ValueError:
                pass
    return None, str(v)


def _canal(x):
    if not isinstance(x, str) or not x.strip():
        return None
    u = _norm(x)
    for clave, nombre in (("INVERSEN", "Inmobiliaria Inversen"), ("LEGADO", "Legado"), ("JM", "Inmobiliaria JM"), ("REFERIDO", "Referido cliente"),
                          ("FUTURO", "Futuro Urbano"), ("ELEMENT", "Element"), ("WLC", "WLC"), ("M PROPERTIES", "M Properties")):
        if clave in u:
            return nombre
    return "Lead" if u == "LEAD" else x.strip().title()[:40]


def leer_ventas(cfg, wb, unidades, hoy=None):
    """unidades: las que ya validó sync.leer(). Devuelve (filas, alertas) del proyecto."""
    hoy = hoy or datetime.date.today()
    C, proyecto = cfg["COLS"], cfg["PROYECTO"]
    ws = wb[cfg["PESTANA"]]
    g = lambda fila, i: fila[i] if i is not None and i < len(fila) else None
    iE, iA = col(C["estado"]) - 1, col(C["apto"]) - 1
    cols, ventas = None, {}
    for fila in ws.iter_rows(min_row=1, max_row=600, values_only=True):
        if cols is None:
            if isinstance(g(fila, iE), str) and _norm(g(fila, iE)) in ("DISPONIBILIDAD", "ESTADO"):
                cols = {}
                for i, h in enumerate(fila):
                    if not isinstance(h, str):
                        continue
                    n = _norm(h)
                    if n == "ASESOR": cols["asesor"] = i
                    elif n == "FECHA RESERVA": cols["reserva"] = i
                    elif n == "FECHA FIRMA": cols["firma"] = i
                    elif n in ("PRECIO VENTA FINAL", "PRECIO VENTA NEGOCIADO"): cols["vf"] = i
                    elif n.startswith("INMOBILIARIA"): cols["canal"] = i
                falta = [k for k in ("asesor", "reserva", "vf") if k not in cols]
                if falta:
                    raise ValueError("no encuentro las columnas de venta: " + ", ".join(falta))
            continue
        estado, apto = g(fila, iE), g(fila, iA)
        if not isinstance(estado, str) or estado.strip()[:3].lower() not in ESTADOS or apto is None:
            continue
        apto = str(int(apto)) if isinstance(apto, float) and apto.is_integer() else str(apto).strip()
        ventas[apto] = fila
    if cols is None:
        raise ValueError("no encuentro la fila de encabezados de la pestaña")
    filas, alertas = [], []
    A = lambda apto, texto: alertas.append({"proyecto": proyecto, "apto": apto, "alerta": texto})
    crudo = []
    for u in unidades:
        if u.get("especial"):
            continue
        f = ventas.get(u["apto"])
        if f is None:
            raise ValueError(f"no encuentro la fila de venta del apartamento {u['apto']}")
        asesor = g(f, cols["asesor"])
        asesor = asesor.strip() if isinstance(asesor, str) and asesor.strip() else None
        fr, fr_mal = _fecha(g(f, cols["reserva"]))
        ff, _ = _fecha(g(f, cols.get("firma")))
        vf = _num(g(f, cols["vf"]))
        vf = vf if vf and vf > 0 else None
        crudo.append((u, asesor, fr, fr_mal, ff, vf, _canal(g(f, cols.get("canal")))))
    # Ventas combinadas: el mismo precio de venta repetido en varias filas del mismo asesor y fecha, muy por encima de cada lista.
    grupos = collections.defaultdict(list)
    for u, asesor, fr, _, _, vf, _ in crudo:
        if u["estado"] != "Disponible" and vf and vf / u["precio"] > 1.25:
            grupos[(vf, asesor, fr)].append(u)
    combinada = {}
    for (vf, _, _), us in grupos.items():
        if len(us) > 1:
            total = sum(x["precio"] for x in us)
            for x in us:
                combinada[x["apto"]] = round(vf * x["precio"] / total, 2)
            A(" + ".join(x["apto"] for x in us), f"Venta combinada: el mismo precio de venta (${vf:,.2f}) está repetido en cada fila. El panel lo cuenta una sola vez, repartido según precio de lista.")
    variantes = collections.defaultdict(set)
    for u, asesor, fr, fr_mal, ff, vf, canal in crudo:
        o = {"proyecto": proyecto, "apto": u["apto"], "nivel": u["nivel"], "estado": u["estado"], "tipo": u["tipo"], "hab": u["hab"], "vista": u["vista"],
             "area": u["total"], "area_int_balcon": round(u["int"] + u["balc"] + u["adic"], 2), "precio_lista": u["precio"],
             "monto": None, "precio_negociado": None, "asesor": None, "fecha_reserva": None, "mes": None, "fecha_firma": None, "canal": None}
        if u["estado"] == "Disponible":
            resto = [b for b in (asesor and "asesor " + asesor, fr and "fecha de reserva " + fr, vf and f"precio de venta ${vf:,.2f}") if b]
            if resto:
                A(u["apto"], "Marcado Disponible pero conserva " + ", ".join(resto) + ". El panel lo cuenta como disponible.")
        elif u["estado"] in ("Reservado", "Vendido"):
            if asesor:
                nombre = NOMBRES.get(_norm(asesor), asesor.title())
                variantes[nombre].add(asesor)
            else:
                nombre = "Sin asesor"
                A(u["apto"], f"{u['estado']} sin asesor.")
            if fr_mal:
                A(u["apto"], f"No se pudo leer la fecha de reserva ({fr_mal}).")
            if fr and not ("2020-01-01" <= fr <= (hoy + datetime.timedelta(days=31)).isoformat()):
                A(u["apto"], f"Fecha de reserva fuera de rango ({fr}); no aparece en las gráficas por mes.")
                fr = None
            elif not fr and not fr_mal:
                A(u["apto"], f"{u['estado']} sin fecha de reserva: no aparece en las gráficas por mes.")
            if fr and ff and ff < fr:
                A(u["apto"], f"La fecha de firma ({ff}) es anterior a la de reserva ({fr}).")
            o.update(asesor=nombre, fecha_reserva=fr, mes=fr[:7] if fr else None, fecha_firma=ff, canal=canal)
            if u["apto"] in combinada:
                o["monto"] = o["precio_negociado"] = combinada[u["apto"]]
            elif vf and 0.75 < vf / u["precio"] < 1.25:
                o["monto"] = o["precio_negociado"] = round(vf, 2)
            else:
                o["monto"] = u["precio"]
                if vf:
                    A(u["apto"], f"El precio de venta registrado (${vf:,.2f}) no corresponde al precio de lista (${u['precio']:,.2f}). El panel usa el precio de lista.")
                elif u["estado"] == "Vendido":
                    A(u["apto"], "Vendido sin precio de venta registrado. El panel usa el precio de lista.")
        filas.append(o)
    for nombre, formas in sorted(variantes.items()):
        if len({_norm(x) for x in formas}) > 1:
            A("Varios", f"El asesor {nombre} aparece escrito de varias formas ({', '.join(sorted(formas))}). El panel los unifica.")
    return filas, alertas


def publicar(raiz, aqui, filas, alertas, fuentes, pendientes):
    """Cifra con la llave pública (RSA-OAEP + AES-256-GCM). No necesita ninguna contraseña."""
    cfg = json.load(open(os.path.join(aqui, "reporte.json"), encoding="utf-8"))
    pub = serialization.load_der_public_key(base64.b64decode(cfg["PUB"]))
    for i, a in enumerate(alertas, 1):
        a["id"] = i
    datos = {"v": 1, "sincronizado": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"), "fuentes": fuentes,
             "pendientes": pendientes, "unidades": filas, "alertas": alertas}
    plano = json.dumps(datos, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    k, iv = AESGCM.generate_key(256), os.urandom(12)
    ct = AESGCM(k).encrypt(iv, plano, None)
    ek = pub.encrypt(k, padding.OAEP(mgf=padding.MGF1(hashes.SHA256()), algorithm=hashes.SHA256(), label=None))
    b = lambda x: base64.b64encode(x).decode()
    json.dump({"v": 1, "cifrado": "RSA-OAEP-SHA256 + AES-256-GCM", "llave": cfg["LLAVE_ID"], "ek": b(ek), "iv": b(iv), "ct": b(ct)},
              open(os.path.join(raiz, "datos", "reporte.enc.json"), "w", encoding="utf-8"))
    return len(filas)
