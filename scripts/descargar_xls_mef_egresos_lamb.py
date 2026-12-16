"""
descargar_xls_mef_egresos_lamb.py
-------------------------------------------------------------------
Descarga los 6 archivos .xls de Consulta Amigable de EGRESOS (MEF)
para la Municipalidad Provincial de Lambayeque (Pliego 140301,
Ejecutora 301238).

  rubro.xls      -> Ejecucion por Rubro de Financiamiento
  categoria.xls  -> Ejecucion por Categoria Presupuestal
  proyecto.xls   -> Detalle de Proyectos de Inversion (Producto/Proyecto)
  fuente.xls     -> Ejecucion por Fuente de Financiamiento
  funcion.xls    -> Ejecucion por Funcion del Gasto
  ranking.xls    -> Todas las municipalidades del Dpto. Lambayeque

MODO DE USO:
    pip install playwright
    playwright install chromium
    python descargar_xls_mef_egresos_lamb.py          -> descarga + push
    python descargar_xls_mef_egresos_lamb.py --nogh    -> descarga sin push
    python descargar_xls_mef_egresos_lamb.py --push    -> solo push de xls/ ya existente

MODO NUBE (GitHub Actions, VERSION 3 - 02-dic-2026):
    python scripts/descargar_xls_mef_egresos_lamb.py --headless --sin-pausa
      --headless   sin ventana de navegador (obligatorio en la nube)
      --sin-pausa  no espera ENTER al terminar
      --nogh       descarga y valida, sin tocar Git
    Codigos de salida: 0 = todo bien (o sin cambios) | 1 = descarga/validacion
    fallida o Git fallido. La corrida de GitHub queda en ROJO y avisa por correo.

VERSION 2 (07-sep-2026) -- motor robusto portado del script de ingresos
que SI funciona en produccion (descargar_xls_mef_ingresos_lamb.py).

DIAGNOSTICO DEL PROBLEMA ORIGINAL:
La version anterior hacia clic en el boton de dimension (Rubro, Categoria,
Producto/Proyecto, etc.) y avanzaba directo al "Exportar" sin confirmar
que el postback del portal MEF ya habia terminado ni que el clic realmente
cambio la tabla mostrada. El UpdatePanel del portal a veces "traga" un
clic simple si llega justo cuando termina el postback anterior. Resultado:
el Exportar se disparaba sobre la tabla de la dimension ANTERIOR ->
archivos duplicados / byte-identicos (categoria.xls, fuente.xls,
funcion.xls, ranking.xls, proyecto.xls terminaban siendo copias entre si).

Esta version agrega los mismos 3 mecanismos que arreglaron el script
de ingresos, mas una verificacion de hash MD5 como red de seguridad
adicional para EGRESOS especificamente:

  1. clic_con_reintento(): polling (revisa cada 1s hasta 18s) en vez de
     un solo chequeo temprano, con hasta 3 intentos por clic y escalada
     a DOBLE clic desde el 2do intento.
  2. Checkpoint de fila: despues de clickear una fila del navegador de
     dimensiones (Nivel de Gobierno, Departamento, Municipalidad...),
     confirma que su radio (input:checked) quedo REALMENTE marcado
     antes de seguir.
  3. Checkpoint del boton de dimension: despues de clickear "Rubro",
     "Categoria Presupuestal", etc., confirma que el boton quedo
     visualmente activo/seleccionado antes de exportar (en vez de
     asumir que 3 segundos de sleep() bastan).
  4. Hash MD5 inmediato: cada archivo se hashea apenas se descarga
     (mientras el navegador sigue abierto y TEMP_DIR sigue accesible)
     y se compara contra los hashes de archivos previos en el mismo
     lote. Si dos archivos de dimensiones DISTINTAS salen con el mismo
     hash, es la senal inequivoca de que el pivote no registro -> se
     marca como fallo en vez de guardarlo silenciosamente.

Se mantiene el criterio "todo o nada" en Git: solo se publica en GitHub
Pages si los 6 archivos se descargaron correctamente Y ninguno quedo
duplicado.
"""

import os
import re
import sys
import hashlib
import subprocess
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    from playwright.sync_api import sync_playwright
except ImportError:
    print("Instalando Playwright...")
    subprocess.run([sys.executable, "-m", "pip", "install", "playwright"], check=True)
    subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"], check=True)
    from playwright.sync_api import sync_playwright

# ══════════════════════════════════════════════════════════════════
# CONFIGURACION
# ══════════════════════════════════════════════════════════════════
# Raiz del repo (carpeta padre de scripts/): asi el script funciona se lance desde donde se lance
RAIZ            = Path(__file__).resolve().parent.parent
CARPETA_DESTINO = RAIZ / "xls"  # el index.html hace fetch("xls/archivo.xls")
PERU            = timezone(timedelta(hours=-5))
RONDAS          = 3    # vueltas completas sobre los archivos que aun faltan (navegador nuevo en cada una)
PAUSA_RONDAS    = 60   # segundos de espera entre rondas (deja respirar al portal del MEF)
EN_ACTIONS      = os.environ.get("GITHUB_ACTIONS") == "true"
ANIO            = "2026"   # FIJO a proposito: se cambia a mano en enero, junto con el dashboard
URL_BASE        = (
    f"https://apps5.mineco.gob.pe/transparencia/Navegador/"
    f"default.aspx?y={ANIO}&ap=Proyecto"
)
FRAME_SELECTOR = "#frame0"

# Codigo de la Municipalidad Provincial de Lambayeque
# Pliego 140301 -- Ejecutora 301238
CODIGO_MUNICIPALIDAD_FILA = "140301-301238: MUNICIPALIDAD"

# Pasos comunes: TOTAL -> Nivel de Gobierno -> Gob.Loc./Mancom.
# -> Departamento -> Municipalidad (MPL). El clic en "TOTAL" y el
# select "Proyecto" se hacen aparte (ver navegar_hasta_mpl).
#
# OJO: "Departamento" es un caso especial. A diferencia de los demas
# botones de este flujo, en el portal de EGRESOS ese control NO expone
# role=button con name="Departamento" (por eso fallaba siempre en ese
# paso puntual pese al motor de reintento). El script original ya lo
# sabia y lo resolvia con un selector por ID: "#ctl00_CPH1_BtnDepartamento".
# Se marca aqui con selector_id en vez de nombre-de-rol para que
# clic_con_reintento() use el locator correcto.
PASOS_MPL = [
    ("Nivel de Gobierno", "M: GOBIERNOS LOCALES", None),
    ("Gob.Loc./Mancom.",  "M: MUNICIPALIDADES",   None),
    ("Departamento",      ": LAMBAYEQUE",         "#ctl00_CPH1_BtnDepartamento"),
    ("Municipalidad",     CODIGO_MUNICIPALIDAD_FILA, None),
]


# --------------------------------------------------------------------
# CLIC CON REINTENTO (polling + escalada a doble clic)
# --------------------------------------------------------------------
def clic_con_reintento(fl, page, rol=None, nombre=None, intentos=3,
                        verificar=None, exacto=True, espera_verificacion=18,
                        selector_id=None):
    """
    Hace clic con reintentos automaticos, escalando a DOBLE CLIC desde el
    2do intento. Usa polling (revisa cada 1s hasta `espera_verificacion`
    segundos) en vez de un solo chequeo -- asi no confunde "el servidor
    esta tardando" con "el clic no sirvio".

    verificar: funcion sin argumentos que retorna True si el clic surtio
    efecto. Si no se pasa, solo se espera el postback y se asume exito.

    selector_id: si se pasa (p.ej. "#ctl00_CPH1_BtnDepartamento"), se usa
    ese selector CSS en vez de get_by_role(rol, name=nombre). Necesario
    para controles del portal que no exponen role=button estandar.
    """
    locator = fl.locator(selector_id) if selector_id else fl.get_by_role(rol, name=nombre, exact=exacto)
    for intento in range(intentos):
        try:
            if intento == 0:
                locator.click(timeout=10000)
            else:
                locator.click(timeout=10000)
                time.sleep(0.3)
                locator.click(timeout=10000)
        except Exception as e:
            print(f"  [AVISO] '{nombre}' no fue accionable a tiempo "
                  f"({e.__class__.__name__}), reintentando...")
            time.sleep(2)
            continue

        try:
            page.wait_for_load_state("networkidle", timeout=5000)
        except Exception:
            pass

        if verificar is None:
            time.sleep(0.8)
            return

        for _ in range(espera_verificacion):
            try:
                if verificar():
                    return
            except Exception:
                pass
            time.sleep(1)

        print(f"  [REINTENTO clic {intento + 1}/{intentos}] '{nombre}' "
              f"no surtio efecto tras {espera_verificacion}s, reintentando...")

    raise RuntimeError(
        f"El clic en '{nombre}' no surtio efecto tras {intentos} intentos "
        f"(ni con doble clic, ni con {espera_verificacion}s de espera cada uno). "
        f"Revisar manualmente."
    )


def clic_fila_con_checkpoint(fl, page, texto_fila, intentos=3,
                              espera_verificacion=18):
    """
    Clickea una fila del navegador de dimensiones y confirma que su
    radio (input:checked) quedo REALMENTE marcado antes de avanzar.
    """
    for intento in range(intentos):
        if intento == 0:
            fl.get_by_role("cell", name=texto_fila).click()
        else:
            fl.get_by_role("cell", name=texto_fila).click()
            time.sleep(0.3)
            fl.get_by_role("cell", name=texto_fila).click()

        try:
            page.wait_for_load_state("networkidle", timeout=5000)
        except Exception:
            pass
        time.sleep(1)

        for _ in range(espera_verificacion):
            try:
                fila = fl.locator(f"tr:has-text('{texto_fila}')").first
                if fila.locator("input:checked").count() > 0:
                    return
            except Exception:
                pass
            time.sleep(1)

        print(f"  [REINTENTO {intento + 1}/{intentos}] '{texto_fila}' no se "
              f"marco, volviendo a clickear (doble clic)...")

    raise RuntimeError(
        f"El nivel '{texto_fila}' no quedo marcado (radio) tras "
        f"{intentos} intentos. Revisar manualmente."
    )


def seleccionar_solo_proyectos(fl, page, intentos=3, espera_verificacion=12):
    """
    Selecciona 'Proyecto' (Solo Proyectos) en el dropdown DrpActProy,
    CON verificacion de que el select realmente quedo en ese valor
    antes de continuar. Este paso no existe en el script de ingresos
    (por eso no se porto igual), pero es indispensable en egresos:
    si el select no registra, todo el flujo se arma sobre el universo
    equivocado.
    """
    select = fl.locator("select[name='ctl00$CPH1$DrpActProy']")
    for intento in range(intentos):
        select.select_option("Proyecto")
        for _ in range(espera_verificacion):
            try:
                if select.input_value() == "Proyecto":
                    return
            except Exception:
                pass
            time.sleep(1)
        print(f"  [REINTENTO {intento + 1}/{intentos}] DrpActProy no quedo "
              f"en 'Proyecto', reintentando...")
    raise RuntimeError(
        "El dropdown 'Solo Proyectos' (DrpActProy) no quedo seleccionado "
        "tras varios intentos. Revisar manualmente."
    )


# --------------------------------------------------------------------
# ESPERA DEL POSTBACK TRAS EL CLIC (v4 - 04-dic-2026)
# El portal del MEF a veces tarda 5-8 s (o mas) en responder al clic de un pivote. Con una espera
# fija (networkidle 5 s + 1.5 s) el script exportaba la tabla ANTERIOR: el sintoma era un archivo
# 'proyecto' identico a 'ranking'. Ahora se espera la RESPUESTA REAL del servidor (el POST del
# postback), tarde lo que tarde (hasta `timeout_ms`), y despues un margen para que se repinte.
# Es una espera "blanda": si no llega ninguna respuesta no falla por si sola; la validacion del
# CONTENIDO del archivo sigue siendo la red de seguridad.
# --------------------------------------------------------------------
def con_espera_postback(page, accion, host="mineco.gob.pe", timeout_ms=20000):
    t0 = time.time()
    try:
        with page.expect_response(
                lambda r: r.request.method == "POST" and host in r.url, timeout=timeout_ms):
            accion()
    except Exception as e:
        if "Timeout" not in e.__class__.__name__:
            raise                       # un fallo real del clic NO se esconde
        print(f"  [AVISO] el portal no respondio al clic en {timeout_ms // 1000}s; "
              f"se continua igual (la validacion del archivo decidira)")
        return False
    espera = time.time() - t0
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass
    time.sleep(2)                       # margen de repintado de la tabla
    print(f"  -> el portal respondio a los {espera:.1f}s")
    return True


def clic_boton_dimension_con_checkpoint(fl, page, nombre_dimension, intentos=3):
    """
    Clickea el boton de dimension (Rubro, Categoria Presupuestal,
    Producto/Proyecto, Fuente, Funcion).

    NOTA (07-sep-2026): la version anterior intentaba verificar el
    pivote leyendo role="columnheader" en la tabla de resultados. Las
    capturas de error confirmaron que el clic SI funcionaba (la tabla
    quedaba correctamente pivotada), pero la verificacion daba falso
    negativo porque esta tabla del portal MEF no expone celdas de
    encabezado con ese rol ARIA -- is_visible() nunca encontraba nada,
    disparaba reintentos y doble-clics innecesarios sobre un boton que
    ya estaba bien, y terminaba en timeout. Se retira esa verificacion
    y se vuelve al patron simple que SI funciona en el script de
    ingresos para este mismo tipo de paso (Fuente/Rubro/Generica):
    clic con reintento + espera de networkidle, sin intentar leer el
    contenido de la tabla. Sigue habiendo una red de seguridad real
    contra el problema original (archivos duplicados): el hash MD5 en
    caliente que se calcula en backup_y_guardar().
    """
    locator = fl.get_by_role("button", name=nombre_dimension, exact=True)

    def _clic():
        if locator.count() == 0:
            # Fallback: coincidencia parcial si el portal abrevia el nombre.
            primera_palabra = nombre_dimension.split()[0]
            print(f"  [AVISO] Boton '{nombre_dimension}' no encontrado exacto, "
                  f"probando '{primera_palabra}'...")
            clic_con_reintento(fl, page, rol="button", nombre=primera_palabra,
                                intentos=intentos, exacto=False)
        else:
            clic_con_reintento(fl, page, rol="button", nombre=nombre_dimension,
                                intentos=intentos, exacto=True)

    # Un solo camino para el clic (con o sin fallback): se espera la respuesta REAL del servidor.
    con_espera_postback(page, _clic)


def fl(page):
    """Devuelve el frame_locator del iframe principal."""
    return page.frame_locator(FRAME_SELECTOR)


def hash_archivo(ruta):
    """MD5 de un archivo. Se llama INMEDIATAMENTE tras la descarga,
    mientras el navegador sigue abierto -- TEMP_DIR de Playwright se
    limpia al cerrar Chromium, asi que leer despues ya es tarde."""
    h = hashlib.md5()
    with open(ruta, "rb") as fbin:
        for bloque in iter(lambda: fbin.read(8192), b""):
            h.update(bloque)
    return h.hexdigest()


def backup_y_guardar(descarga, nombre):
    """Guarda el archivo descargado en xls/ con backup previo.
    Retorna (ruta_destino, hash_md5) -- el hash se calcula ya, con el
    archivo recien escrito, para poder comparar duplicados en caliente."""
    destino = CARPETA_DESTINO / nombre
    if destino.exists() and not EN_ACTIONS:   # en la nube el respaldo es el historial de Git
        respaldo = CARPETA_DESTINO / "_respaldo_anterior" / nombre
        respaldo.parent.mkdir(exist_ok=True)
        import shutil
        shutil.copy(destino, respaldo)
        print(f"  -> Backup guardado en {respaldo}")
    descarga.save_as(destino)
    h = hash_archivo(destino)
    print(f"  [OK] {nombre} -> {destino.resolve()}  (md5 {h[:8]}...)")
    return destino, h


# --------------------------------------------------------------------
# GIT: commit + push automatico (solo si 6/6 exitosos y sin duplicados)
# --------------------------------------------------------------------
def _git(*args):
    return subprocess.run(["git", *args], cwd=str(RAIZ), capture_output=True,
                          text=True, encoding="utf-8", errors="replace")


def preparar_git_ci():
    """En GitHub Actions no hay usuario de git: se define uno para poder hacer commit."""
    if EN_ACTIONS:
        _git("config", "user.name", "mpl-egresos-bot")
        _git("config", "user.email", "mpl-egresos-bot@users.noreply.github.com")
        # Igual que Git en Windows: CRLF -> LF al commitear (evita archivos 100% modificados)
        _git("config", "core.autocrlf", "input")


def git_push_automatico():
    """add xls/ -> commit -> push. Retorna True si quedo publicado (o sin cambios)."""
    fecha_hoy = datetime.now(PERU).strftime("%d/%m/%Y")
    mensaje   = f"data: actualizacion diaria XLS egresos {fecha_hoy}"
    preparar_git_ci()

    print("\n" + "-" * 60)
    print("  GIT -- Publicando en GitHub Pages")
    print("-" * 60)

    for nombre_paso, cmd in (("git add", ["add", "xls/"]),
                             ("git commit", ["commit", "-m", mensaje]),
                             ("git push", ["push", "origin", "main"])):
        print(f"  -> {nombre_paso}...", end=" ", flush=True)
        r = _git(*cmd)
        salida = r.stdout + r.stderr

        # Alguien (tu PC o la nube) subio algo mientras tanto: se integra y se reintenta UNA vez.
        if r.returncode != 0 and cmd[0] == "push" and any(
                t in salida for t in ("rejected", "fetch first", "non-fast-forward")):
            print("rechazado (el repo avanzo). Integro con pull --rebase y reintento...")
            r = _git("pull", "--rebase", "origin", "main")
            if r.returncode == 0:
                r = _git("push", "origin", "main")
            salida = r.stdout + r.stderr

        if r.returncode == 0:
            print("OK")
            if cmd[0] == "commit" and r.stdout.strip():
                print(f"     {r.stdout.strip().splitlines()[0]}")
        else:
            if any(t in salida for t in ("nothing to commit", "nothing added to commit",
                                         "no changes added to commit")):
                print("(sin cambios que commitear)")
                return True
            print("FALLO")
            print(f"     {salida.strip()[:400]}")
            return False

    print("\n  OK -- GitHub Pages actualizado correctamente.")
    print(f'     Commit: "{mensaje}"')
    return True


# --------------------------------------------------------------------
# VALIDACION DEL CONTENIDO (compuerta antes de Git)
# --------------------------------------------------------------------
def detectar_tipo(html):
    """Tipo real de un XLS del MEF segun la 1a celda del encabezado (misma logica que app.js)."""
    for fila in re.findall(r"<tr[^>]*>(.*?)</tr>", html, re.S):
        celdas = re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", fila, re.S)
        if not celdas:
            continue
        d = re.sub(r"<[^>]+>", "", celdas[0]).replace("&nbsp;", "").strip()
        if re.match(r"^Rubro$", d, re.I):                 return "rubro"
        if re.match(r"^Fuente de Financiamiento", d, re.I): return "fuente"
        if re.match(r"^Funci", d, re.I):                  return "funcion"
        if re.match(r"^Proyecto$", d, re.I):              return "proyecto"
        if re.match(r"^Categor", d, re.I):                return "categoria"
        if re.match(r"^Municipalidad$", d, re.I):         return "ranking"
    return None


def validar_contenido(nombre):
    """Devuelve None si el archivo es valido, o un texto con el problema.
    Un archivo 'vacio' o de otro anio NO debe publicarse (pisaria datos buenos)."""
    ruta = CARPETA_DESTINO / nombre
    try:
        b = ruta.read_bytes()
    except OSError as e:
        return f"no se pudo leer: {e}"
    try:
        t = b.decode("utf-8")
    except UnicodeDecodeError:
        t = b.decode("latin-1")
    esperado = nombre.replace(".xls", "")
    real = detectar_tipo(t)
    if real != esperado:
        return f"tipo esperado '{esperado}' pero el contenido es '{real}' (el pivote no se aplico)"
    if len(b) < 5000:
        return f"tamano sospechoso ({len(b)} bytes)"
    plano = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", t))   # sin etiquetas HTML
    if not re.search(rf"Año de Ejecución:\s*{ANIO}\b", plano):
        return f"no dice 'Año de Ejecución: {ANIO}'"
    if "140301-301238" not in t:
        return "no aparece la MPL (140301-301238)"
    if "Proyectos" not in t:
        return "no esta en modo 'Solo Proyectos'"
    if t.count("<tr") < 8:
        return f"muy pocas filas ({t.count('<tr')})"
    return None


# --------------------------------------------------------------------
# FLUJO COMUN: bajar hasta la MPL, con reintentos y checkpoint de fila
# --------------------------------------------------------------------
def navegar_hasta_mpl(page):
    """
    Navega desde la URL inicial hasta la MPL (140301), con
    clic_con_reintento() en cada boton y checkpoint de radio en cada
    fila seleccionada. Incluye el paso "Solo Proyectos" que el script
    de ingresos no necesita.
    """
    print(f"  -> Cargando {URL_BASE}")
    page.goto(URL_BASE)
    try:
        page.wait_for_load_state("networkidle", timeout=5000)
    except Exception:
        pass

    f = fl(page)

    # Solo Proyectos (con verificacion -- el unico paso del script
    # original que jamas tuvo checkpoint alguno)
    seleccionar_solo_proyectos(f, page)
    time.sleep(1)

    # TOTAL
    clic_con_reintento(f, page, rol="cell", nombre="TOTAL", intentos=3)

    for etiqueta_boton, texto_fila, selector_id in PASOS_MPL:
        print(f"  -> {etiqueta_boton} | {texto_fila}")

        clic_con_reintento(
            f, page, rol="button", nombre=etiqueta_boton, intentos=3,
            selector_id=selector_id,
            verificar=lambda tf=texto_fila: f.get_by_role("cell", name=tf).first.is_visible()
        )
        time.sleep(1)  # margen extra: el servidor del MEF a veces es lento

        clic_fila_con_checkpoint(f, page, texto_fila, intentos=3)

    time.sleep(1.5)


def navegar_hasta_departamento(page):
    """Igual que navegar_hasta_mpl pero se detiene en Departamento
    (Lambayeque), sin fijar una municipalidad especifica. Usado por
    ranking.xls, que exporta agrupado por Municipalidad."""
    print(f"  -> Cargando {URL_BASE}")
    page.goto(URL_BASE)
    try:
        page.wait_for_load_state("networkidle", timeout=5000)
    except Exception:
        pass

    f = fl(page)

    seleccionar_solo_proyectos(f, page)
    time.sleep(1)

    clic_con_reintento(f, page, rol="cell", nombre="TOTAL", intentos=3)

    pasos_hasta_departamento = PASOS_MPL[:3]  # Nivel Gob. -> Gob.Loc. -> Departamento
    for etiqueta_boton, texto_fila, selector_id in pasos_hasta_departamento:
        print(f"  -> {etiqueta_boton} | {texto_fila}")
        clic_con_reintento(
            f, page, rol="button", nombre=etiqueta_boton, intentos=3,
            selector_id=selector_id,
            verificar=lambda tf=texto_fila: f.get_by_role("cell", name=tf).first.is_visible()
        )
        time.sleep(1)
        clic_fila_con_checkpoint(f, page, texto_fila, intentos=3)

    time.sleep(1.5)


def exportar(f, page, nombre_archivo):
    """Clic en 'Exportar' con reintento si el primer clic no dispara
    la descarga. Retorna (ruta_guardada, hash_md5)."""
    print(f"  -> Exportando {nombre_archivo}")
    descarga = None
    for intento in range(2):
        try:
            with page.expect_download(timeout=15000) as descarga_info:
                if intento == 0:
                    f.get_by_role("link", name="Exportar").click()
                else:
                    print("  [REINTENTO Exportar] no se disparo la "
                          "descarga, reintentando con doble clic...")
                    f.get_by_role("link", name="Exportar").click()
                    time.sleep(0.3)
                    f.get_by_role("link", name="Exportar").click()
            descarga = descarga_info.value
            break
        except Exception:
            if intento == 1:
                raise RuntimeError(
                    "El clic en 'Exportar' no disparo la descarga tras "
                    "2 intentos. Revisar manualmente."
                )
    return backup_y_guardar(descarga, nombre_archivo)


def esperar_fin_cargando(f, timeout_s=90):
    """
    (16-dic-2026, portado de mpjlo-egresos) El portal muestra "Cargando..." mientras
    arma la tabla. Tras un pivote pesado (p. ej. Producto/Proyecto con muchos proyectos)
    el POST responde rapido, pero la tabla tarda 5-10 s en pintarse; si se exporta en ese
    momento sale la tabla ANTERIOR (el sintoma: proyecto.xls = ranking).
    Aqui se espera a que el texto visible "Cargando..." desaparezca.
    Espera "blanda": si vence el tiempo, sigue y la validacion de contenido decide.
    """
    t0 = time.time()
    while time.time() - t0 < timeout_s:
        try:
            if "Cargando..." not in f.locator("body").inner_text(timeout=10_000):
                time.sleep(1)       # margen de repintado
                return True
        except Exception:
            pass
        time.sleep(1)
    print(f"  [AVISO] la tabla siguio 'Cargando...' {timeout_s}s; se continua igual")
    return False


# --------------------------------------------------------------------
# DESCARGA DE CADA ARCHIVO
# --------------------------------------------------------------------
def descargar_rubro(page):
    navegar_hasta_mpl(page)
    f = fl(page)
    print("  -> Pivotando a 'Rubro'")
    clic_boton_dimension_con_checkpoint(f, page, "Rubro")
    time.sleep(1.5)
    esperar_fin_cargando(f)
    return exportar(f, page, "rubro.xls")


def descargar_categoria(page):
    navegar_hasta_mpl(page)
    f = fl(page)
    print("  -> Pivotando a 'Categoria Presupuestal'")
    clic_boton_dimension_con_checkpoint(f, page, "Categoría Presupuestal")
    time.sleep(1.5)
    esperar_fin_cargando(f)
    return exportar(f, page, "categoria.xls")


def descargar_proyecto(page):
    navegar_hasta_mpl(page)
    f = fl(page)
    # Boton real del portal: "Producto/Proyecto" (literal, sin espacios
    # alrededor de la barra -- confirmado, NO usar split("/") como
    # heuristica de fallback, es el nombre exacto del boton)
    print("  -> Pivotando a 'Producto/Proyecto'")
    clic_boton_dimension_con_checkpoint(f, page, "Producto/Proyecto")
    time.sleep(1.5)
    esperar_fin_cargando(f)
    return exportar(f, page, "proyecto.xls")


def descargar_fuente(page):
    navegar_hasta_mpl(page)
    f = fl(page)
    print("  -> Pivotando a 'Fuente'")
    clic_boton_dimension_con_checkpoint(f, page, "Fuente")
    time.sleep(1.5)
    esperar_fin_cargando(f)
    return exportar(f, page, "fuente.xls")


def descargar_funcion(page):
    navegar_hasta_mpl(page)
    f = fl(page)
    print("  -> Pivotando a 'Función'")
    clic_boton_dimension_con_checkpoint(f, page, "Función")
    time.sleep(1.5)
    esperar_fin_cargando(f)
    return exportar(f, page, "funcion.xls")


def descargar_ranking(page):
    """
    ranking.xls -- baja hasta Departamento (Lambayeque), clic en
    'Municipalidad' SIN seleccionar ninguna fila -> lista las
    municipalidades del departamento -> Exportar.
    """
    navegar_hasta_departamento(page)
    f = fl(page)
    print("  -> Boton 'Municipalidad' (sin seleccionar fila)")
    con_espera_postback(page, lambda: clic_con_reintento(
        f, page, rol="button", nombre="Municipalidad", intentos=3))
    time.sleep(1.5)
    esperar_fin_cargando(f)
    return exportar(f, page, "ranking.xls")


# --------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------
TAREAS = [
    ("rubro.xls",     descargar_rubro),
    ("categoria.xls", descargar_categoria),
    ("proyecto.xls",  descargar_proyecto),
    ("fuente.xls",    descargar_fuente),
    ("funcion.xls",   descargar_funcion),
    ("ranking.xls",   descargar_ranking),
]


def intentar(page, nombre, fn, intentos=2):
    """Ejecuta la descarga de un archivo con hasta `intentos` intentos (el MEF a veces se cuelga)."""
    ultimo = None
    for n in range(1, intentos + 1):
        try:
            return fn(page)
        except Exception as e:
            ultimo = e
            print(f"  [ERROR intento {n}/{intentos}] {e}")
            if n < intentos:
                time.sleep(5)
    captura = RAIZ / f"error_{nombre}.png"
    try:
        page.screenshot(path=str(captura), full_page=True)
        print(f"  [DIAGNOSTICO] Captura: {captura}")
    except Exception:
        pass
    raise ultimo


def avisar_si_anio_desfasado():
    """El año de consulta es FIJO a proposito (el cambio de año del dashboard se hace a mano).
    Si el calendario ya paso a otro año, lo deja escrito en el log de cada corrida."""
    hoy = datetime.now(PERU).year
    if int(ANIO) != hoy:
        print(f"[AVISO] El script consulta el año {ANIO} pero ya estamos en {hoy}. "
              f"Cuando el dashboard este listo para {hoy}, cambia ANIO en este script.")


def main():
    args = sys.argv[1:]
    hacer_push = "--nogh" not in args
    solo_push  = "--push" in args
    headless   = "--headless" in args
    sin_pausa  = "--sin-pausa" in args or headless

    print("=" * 60)
    print("  Descarga XLS -- Consulta Amigable de EGRESOS")
    print(f"  Municipalidad Provincial de Lambayeque - {ANIO}")
    print(f"  Destino: {CARPETA_DESTINO}")
    print(f"  Inicio : {datetime.now(PERU):%Y-%m-%d %H:%M:%S} (hora Peru) | nube={EN_ACTIONS}")
    print("=" * 60)

    CARPETA_DESTINO.mkdir(exist_ok=True)
    avisar_si_anio_desfasado()

    if solo_push:
        print("Modo --push: solo haciendo commit+push de xls/ existente")
        sys.exit(0 if git_push_automatico() else 1)

    exitosos   = []   # nombres
    fallidos   = []
    duplicados = []   # nombres que salieron con hash repetido
    hashes_vistos = {}  # hash -> primer nombre que lo produjo (de los ya ACEPTADOS)
    pendientes = list(TAREAS)

    for ronda in range(1, RONDAS + 1):
        if ronda > 1:
            print(f"\n>>> RONDA {ronda}/{RONDAS}: reintento de {[n for n, _ in pendientes]} "
                  f"con navegador NUEVO tras {PAUSA_RONDAS}s de espera")
            time.sleep(PAUSA_RONDAS)
        fallidos, duplicados = [], []

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=headless, slow_mo=0 if headless else 200)
            page    = browser.new_page(viewport={"width": 1366, "height": 900}, locale="es-PE")
            page.set_default_timeout(30000)

            for i, (nombre, fn) in enumerate(pendientes, 1):
                print(f"\n[{i}/{len(pendientes)}] {nombre}")
                print("-" * 40)
                try:
                    _, h = intentar(page, nombre, fn)

                    if h in hashes_vistos:
                        print(f"  [ERROR] {nombre} salio IDENTICO a "
                              f"{hashes_vistos[h]} (md5 {h[:8]}...). "
                              f"El pivote de dimension no registro.")
                        duplicados.append(nombre)
                        fallidos.append(nombre)
                        continue

                    problema = validar_contenido(nombre)
                    if problema:
                        print(f"  [ERROR] {nombre} no paso la validacion: {problema}")
                        fallidos.append(nombre)
                        continue

                    hashes_vistos[h] = nombre
                    exitosos.append(nombre)
                    time.sleep(2)  # pausa entre archivos, respiro para el servidor MEF
                except Exception as e:
                    print(f"  [ERROR] {nombre}: {e}")
                    fallidos.append(nombre)
                    # No se detiene el lote -- sigue con el siguiente archivo.

            if not sin_pausa and ronda == RONDAS:
                input("\nPresiona ENTER para cerrar el navegador...")
            browser.close()

        pendientes = [(n, f) for n, f in TAREAS if n not in exitosos]
        if not pendientes:
            break

    # -- Resumen ---------------------------------------------------
    print("\n" + "=" * 60)
    print("  RESUMEN DE DESCARGA")
    print("=" * 60)
    for n in exitosos:
        print(f"  OK  {n}")
    for n in fallidos:
        etiqueta = "DUPLICADO (mismo contenido que otro archivo)" if n in duplicados else "revisar manualmente"
        print(f"  X   {n}  <- {etiqueta}")

    # -- Decision Git: todo o nada -----------------------------------
    total_esperado = len(TAREAS)
    if len(exitosos) == total_esperado and not fallidos:
        if hacer_push:
            if not git_push_automatico():
                sys.exit(1)
        else:
            print("\nPush omitido por --nogh.")
    else:
        print("\n" + "=" * 60)
        print("  GIT -- NO SE SUBIO NADA AL REPOSITORIO")
        print("=" * 60)
        print(f"  {len(fallidos)} de {total_esperado} archivo(s) fallaron "
              f"o quedaron duplicados.")
        if duplicados:
            print(f"  Duplicados detectados: {', '.join(duplicados)}")
        print("  El repositorio queda sin cambios para evitar publicar datos incompletos.")
        print(f"\n  Descarga manual: {URL_BASE}")
        sys.exit(1)


if __name__ == "__main__":
    main()
