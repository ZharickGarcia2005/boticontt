from __future__ import annotations

import re
import shutil
import sys
import traceback
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import yaml
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from playwright.sync_api import (
    BrowserContext,
    Page,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)


BASE_DIR = Path(__file__).resolve().parent
LOG_PATH = BASE_DIR / "bot_iconta.log"

REPORTE_COLUMNAS_INTERNAS = [
    "nombre_original",
    "nombre_limpio_busqueda",
    "identificacion_referencia",
    "estado",
    "detalle",
    "fecha_hora",
    "captura",
]

ESTADO_OK = "OK"
ESTADO_NO_ENCONTRADO_NOMBRE = "NO ENCONTRADO POR NOMBRE"
ESTADO_MULTIPLES_COINCIDENCIAS = "MULTIPLES COINCIDENCIAS"
ESTADO_SIN_BOTON_EDITAR = "ENCONTRADO SIN BOTON EDITAR"
ESTADO_ERROR_ENTRAR_EDITAR = "ERROR AL ENTRAR A EDITAR"
ESTADO_ERROR_GUARDAR = "ERROR AL GUARDAR"
ESTADO_ERROR_GENERAL = "ERROR GENERAL"

COLUMNAS_NOMBRE_PRIORIDAD = [
    "NOMBRE COMPLETO",
    "RAZON SOCIAL",
    "CLIENTE",
    "PROVEEDOR",
    "NOMBRES",
    "APELLIDOS",
    "NOMBRE",
]
COLUMNAS_NOMBRES = ["NOMBRES", "NOMBRE"]
COLUMNAS_APELLIDOS = ["APELLIDOS", "APELLIDO"]
COLUMNAS_IDENTIFICACION = ["IDENTIFICACION", "RUC", "CEDULA"]


@dataclass
class RegistroBusqueda:
    nombre_original: str
    nombre_limpio: str
    identificacion: str = ""


class BotError(Exception):
    pass


class PantallaNoEncontradaError(BotError):
    pass


class ClienteError(BotError):
    pass


class ProveedorError(BotError):
    pass


class DatosAdicionalesError(BotError):
    pass


class GuardadoError(BotError):
    pass


class NavegadorCerradoError(BotError):
    pass


def log(mensaje: str) -> None:
    linea = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {mensaje}"
    print(linea, flush=True)
    with LOG_PATH.open("a", encoding="utf-8") as archivo:
        archivo.write(linea + "\n")


def normalizar_valor(valor: Any) -> str:
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return ""
    except TypeError:
        pass
    texto = str(valor).strip()
    if texto.endswith(".0") and texto[:-2].isdigit():
        texto = texto[:-2]
    return re.sub(r"\s+", " ", texto)


def quitar_acentos(texto: str) -> str:
    normalizado = unicodedata.normalize("NFD", texto)
    return "".join(caracter for caracter in normalizado if unicodedata.category(caracter) != "Mn")


def normalizar_texto(valor: Any) -> str:
    texto = quitar_acentos(normalizar_valor(valor)).upper()
    return re.sub(r"\s+", " ", texto).strip()


def limpiar_texto_busqueda(valor: Any) -> str:
    texto = quitar_acentos(normalizar_valor(valor)).upper()
    texto = re.sub(r"[\r\n\t]+", " ", texto)
    texto = re.sub(r"[^A-Z0-9 ]+", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def normalizar_clave(valor: Any) -> str:
    return limpiar_texto_busqueda(valor)


def normalizar_nombre_columna(valor: Any) -> str:
    return limpiar_texto_busqueda(valor)


def navegador_cerrado(exc: BaseException) -> bool:
    actual: BaseException | None = exc
    visitados: set[int] = set()
    while actual is not None and id(actual) not in visitados:
        visitados.add(id(actual))
        texto = f"{type(actual).__name__}: {actual}"
        if (
            isinstance(actual, NavegadorCerradoError)
            or "TargetClosedError" in texto
            or "Target page, context or browser has been closed" in texto
            or "Browser has been closed" in texto
        ):
            return True
        actual = actual.__cause__ or actual.__context__
    return False


def cargar_configuracion() -> dict[str, Any]:
    ruta = BASE_DIR / "config.yaml"
    with ruta.open("r", encoding="utf-8") as archivo:
        config = yaml.safe_load(archivo) or {}

    config.setdefault("archivo_excel", "usuarios_identificacion_no_encontrados.xlsx")
    config.setdefault("hoja_excel", "Hoja1")
    config.setdefault("columna_busqueda", "NOMBRE")
    config.setdefault("etiqueta_busqueda_reporte", "Nombre")
    config.setdefault("archivo_reporte", "reporte_resultados_identificacion.xlsx")
    config.setdefault("url_busqueda_registros", "https://sistema.iconta.ec/persona/lista")
    config.setdefault("habilitar_automatizacion", True)
    config.setdefault("modo_prueba", False)
    config.setdefault("limite_prueba", 3)
    config.setdefault("reanudacion", True)
    config.setdefault("reiniciar_reporte", False)
    config.setdefault("intentos_por_registro", 2)
    config.setdefault("mantener_navegador_abierto_al_final", True)
    config.setdefault("esperar_login_manual_segundos", 300)
    config.setdefault("carpeta_capturas", "capturas_errores")
    config.setdefault("perfil_navegador", "perfil_playwright")
    config.setdefault("detener_si_errores_seguidos", 3)
    config.setdefault("navegador", {})
    config.setdefault("selectores", {})
    config.setdefault("automatizacion_personas", {})

    config["navegador"].setdefault("canal", "msedge")
    config["navegador"].setdefault("ruta_ejecutable", "")
    config["navegador"].setdefault("headless", False)
    config["navegador"].setdefault("chromium_sandbox", True)
    config["navegador"].setdefault("slow_mo_ms", 150)
    config["navegador"].setdefault("timeout_ms", 15000)
    config["navegador"].setdefault("esperar_despues_de_click_ms", 800)

    automatizacion = config["automatizacion_personas"]
    automatizacion.setdefault("marcar_cliente", True)
    automatizacion.setdefault("marcar_proveedor", True)
    automatizacion.setdefault("es_sujeto_retencion", True)
    automatizacion.setdefault("aplica_ret_iva_bienes", False)
    automatizacion.setdefault("aplica_ret_iva_servicios", False)
    automatizacion.setdefault("aplica_ret_fuente", True)
    automatizacion.setdefault("retencion_renta_prefijo", "314D")
    automatizacion.setdefault("registra_informacion_bancaria", False)
    automatizacion.setdefault("dato_adicional", {})
    dato_adicional = automatizacion["dato_adicional"]
    dato_adicional.setdefault("habilitado", True)
    dato_adicional.setdefault("detalle", "DATOS ADICIONALES")
    dato_adicional.setdefault("valor", "000")
    dato_adicional.setdefault("activo", True)

    selectores = config["selectores"]
    selectores.setdefault(
        "campo_busqueda",
        [
            "input[placeholder='Buscar en tabla']:not([id$='__virtual'])",
            "input[placeholder*='Buscar en tabla' i]",
            ".dataTables_filter input",
            "input[type='search']",
            "input[placeholder*='Buscar' i]",
            "input[name*='buscar' i]",
            "input[id*='buscar' i]",
            "input[name*='search' i]",
            "input[id*='search' i]",
        ],
    )
    selectores.setdefault(
        "boton_buscar",
        [
            ".input-group:has(input[placeholder='Buscar en tabla']:not([id$='__virtual'])) .input-group-text",
            "button:has(i.fa-search)",
            "button:has(.fa-search)",
            "button:has-text('Buscar')",
            "[role='button']:has-text('Buscar')",
            "button[aria-label*='Buscar' i]",
        ],
    )
    selectores.setdefault(
        "boton_guardar",
        [
            "button:has-text('Guardar')",
            "button:has-text('Grabar')",
            "input[type='submit'][value*='Guardar' i]",
            "input[type='submit'][value*='Grabar' i]",
            "[role='button']:has-text('Guardar')",
        ],
    )
    selectores.setdefault(
        "mensaje_guardado",
        [
            "text=/guardado|actualizado|grabado|exitoso|exito|correctamente/i",
        ],
    )
    selectores.setdefault(
        "mensaje_error_guardado",
        [
            "text=/error|no se pudo|fallo|obligatorio|required|invalido/i",
        ],
    )
    return config


def mostrar_configuracion(config: dict[str, Any]) -> None:
    log("Configuracion cargada:")
    for clave in (
        "archivo_excel",
        "hoja_excel",
        "columna_busqueda",
        "archivo_reporte",
        "modo_prueba",
        "limite_prueba",
        "reanudacion",
        "reiniciar_reporte",
        "mantener_navegador_abierto_al_final",
    ):
        log(f"  {clave} = {config.get(clave)}")


def obtener_columna(datos: pd.DataFrame, candidatos: list[str]) -> str:
    columnas = {normalizar_nombre_columna(columna): columna for columna in datos.columns}
    for candidato in candidatos:
        columna = columnas.get(normalizar_nombre_columna(candidato))
        if columna:
            return columna
    return ""


def cargar_registros_busqueda(config: dict[str, Any]) -> list[RegistroBusqueda]:
    ruta_excel = BASE_DIR / str(config["archivo_excel"])
    if not ruta_excel.exists():
        raise FileNotFoundError(f"No existe el Excel configurado: {ruta_excel}")

    datos = pd.read_excel(
        ruta_excel,
        sheet_name=str(config["hoja_excel"]),
        dtype=str,
        engine="openpyxl",
        keep_default_na=False,
    )
    columna_identificacion = obtener_columna(datos, COLUMNAS_IDENTIFICACION)
    columna_nombres = obtener_columna(datos, COLUMNAS_NOMBRES)
    columna_apellidos = obtener_columna(datos, COLUMNAS_APELLIDOS)
    columna_nombre_unico = obtener_columna(datos, COLUMNAS_NOMBRE_PRIORIDAD)

    usar_columnas_separadas = bool(columna_nombres and columna_apellidos)
    if usar_columnas_separadas:
        log(f"Busqueda por nombre usando columnas separadas: {columna_nombres} + {columna_apellidos}")
    elif columna_nombre_unico:
        log(f"Busqueda por nombre usando columna: {columna_nombre_unico}")
    else:
        raise ValueError(
            "No se encontro una columna de nombre para buscar. "
            "Columnas aceptadas: NOMBRE, RAZON SOCIAL, RAZON SOCIAL con tilde, "
            "NOMBRES/APELLIDOS, NOMBRE COMPLETO, CLIENTE o PROVEEDOR."
        )

    registros: list[RegistroBusqueda] = []
    for _, fila in datos.iterrows():
        if usar_columnas_separadas:
            nombre_original = normalizar_valor(
                f"{normalizar_valor(fila.get(columna_nombres, ''))} {normalizar_valor(fila.get(columna_apellidos, ''))}"
            )
        else:
            nombre_original = normalizar_valor(fila.get(columna_nombre_unico, ""))
        nombre_limpio = limpiar_texto_busqueda(nombre_original)
        identificacion = normalizar_valor(fila.get(columna_identificacion, "")) if columna_identificacion else ""
        if not nombre_limpio:
            continue
        registros.append(
            RegistroBusqueda(
                nombre_original=nombre_original,
                nombre_limpio=nombre_limpio,
                identificacion=identificacion,
            )
        )

    log(f"Total de registros con nombre en Excel: {len(registros)}")

    if bool(config.get("modo_prueba", False)):
        limite = int(config.get("limite_prueba", 3))
        log(f"Modo prueba activo: se procesaran {min(limite, len(registros))} registro(s).")
        return registros[:limite]

    log("Modo produccion activo: se procesaran todos los registros pendientes.")
    return registros


def confirmar_ejecucion(config: dict[str, Any], total: int) -> None:
    if bool(config.get("modo_prueba", False)):
        return
    log("ATENCION: modo_prueba esta en false.")
    log(f"El bot intentara actualizar {total} registro(s) en iConta.")
    confirmacion = input("Escribe CONTINUAR para ejecutar cambios reales en iConta: ").strip()
    if confirmacion != "CONTINUAR":
        log("Ejecucion cancelada por el usuario.")
        sys.exit(0)


def clave_registro(registro: RegistroBusqueda) -> str:
    return f"{registro.nombre_limpio}|{normalizar_clave(registro.identificacion)}"


def clave_resultado(resultado: dict[str, str]) -> str:
    nombre_limpio = normalizar_clave(resultado.get("nombre_limpio_busqueda", ""))
    identificacion = normalizar_clave(resultado.get("identificacion_referencia", ""))
    return f"{nombre_limpio}|{identificacion}"


def crear_resultado(
    registro: RegistroBusqueda,
    estado: str,
    detalle: str,
    captura: str = "",
) -> dict[str, str]:
    return {
        "nombre_original": registro.nombre_original,
        "nombre_limpio_busqueda": registro.nombre_limpio,
        "identificacion_referencia": registro.identificacion,
        "estado": estado,
        "detalle": detalle,
        "fecha_hora": f"{datetime.now():%Y-%m-%d %H:%M:%S}",
        "captura": captura,
    }


def guardar_reporte(resultados: list[dict[str, str]], config: dict[str, Any]) -> Path:
    ruta = BASE_DIR / str(config["archivo_reporte"])
    df = pd.DataFrame(resultados, columns=REPORTE_COLUMNAS_INTERNAS)
    df.to_excel(ruta, index=False, engine="openpyxl")

    wb = load_workbook(ruta)
    ws = wb.active
    ws.title = "Resultados"
    ws.freeze_panes = "A2"
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font

    for columna in ws.columns:
        letra = columna[0].column_letter
        ancho = min(max(len(str(cell.value or "")) for cell in columna) + 3, 90)
        ws.column_dimensions[letra].width = ancho

    if ws.max_row >= 2:
        ref = f"A1:{ws.cell(row=1, column=ws.max_column).column_letter}{ws.max_row}"
        tabla = Table(displayName="TablaResultados", ref=ref)
        tabla.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tabla)
    wb.save(ruta)
    return ruta


def leer_campo_fila(fila: pd.Series, candidatos: list[str]) -> str:
    normalizados = {normalizar_texto(columna): columna for columna in fila.index}
    for candidato in candidatos:
        columna = normalizados.get(normalizar_texto(candidato))
        if columna:
            valor = normalizar_valor(fila.get(columna))
            if valor:
                return valor
    return ""


def cargar_resultados_previos(config: dict[str, Any]) -> list[dict[str, str]]:
    ruta = BASE_DIR / str(config["archivo_reporte"])
    if not ruta.exists():
        return []
    try:
        df = pd.read_excel(ruta, engine="openpyxl", keep_default_na=False)
    except Exception as exc:
        log(f"No se pudo leer el reporte previo para reanudar: {exc}")
        return []

    resultados: list[dict[str, str]] = []
    for _, fila in df.iterrows():
        nombre_limpio = leer_campo_fila(
            fila,
            ["nombre_limpio_busqueda", "Nombre limpio usado en la busqueda", "Nombre limpio"],
        )
        if not nombre_limpio:
            continue
        resultados.append(
            {
                "nombre_original": leer_campo_fila(fila, ["nombre_original", "Nombre original", "NOMBRE"]),
                "nombre_limpio_busqueda": nombre_limpio,
                "identificacion_referencia": leer_campo_fila(
                    fila,
                    ["identificacion_referencia", "Identificacion/RUC", "Identificacion", "IDENTIFICACION", "RUC"],
                ),
                "estado": leer_campo_fila(fila, ["estado", "Estado", "Estado final", "Accion realizada", "Accion"]),
                "detalle": leer_campo_fila(fila, ["detalle", "Detalle", "Observacion"]),
                "fecha_hora": leer_campo_fila(fila, ["fecha_hora", "Fecha hora"]) or f"{datetime.now():%Y-%m-%d %H:%M:%S}",
                "captura": leer_campo_fila(fila, ["captura", "Ruta captura", "Captura"]),
            }
        )
    return resultados


def filtrar_pendientes(
    registros: list[RegistroBusqueda],
    resultados_previos: list[dict[str, str]],
) -> list[RegistroBusqueda]:
    completados = {
        clave_resultado(resultado)
        for resultado in resultados_previos
        if normalizar_texto(resultado.get("estado", "")) == ESTADO_OK
    }
    pendientes = [registro for registro in registros if clave_registro(registro) not in completados]
    if completados:
        log(
            f"Reanudacion activa: {len(registros) - len(pendientes)} registro(s) con estado OK "
            f"se saltaran; quedan {len(pendientes)} pendiente(s)."
        )
    return pendientes


def agregar_resultado_y_guardar(
    resultados: list[dict[str, str]],
    resultado: dict[str, str],
    config: dict[str, Any],
) -> None:
    clave_nueva = clave_resultado(resultado)
    reemplazado = False
    for indice, previo in enumerate(resultados):
        if clave_resultado(previo) == clave_nueva:
            resultados[indice] = resultado
            reemplazado = True
            break
    if not reemplazado:
        resultados.append(resultado)
    guardar_reporte(resultados, config)


def reiniciar_reporte_si_corresponde(config: dict[str, Any]) -> None:
    if not bool(config.get("reiniciar_reporte", False)):
        return
    ruta_reporte = (BASE_DIR / str(config["archivo_reporte"])).resolve()
    ruta_excel = (BASE_DIR / str(config["archivo_excel"])).resolve()
    if ruta_reporte == ruta_excel:
        raise BotError("Proteccion activa: archivo_reporte no puede ser el mismo archivo_excel.")
    if not ruta_reporte.exists():
        log("reiniciar_reporte=true: no existe reporte previo.")
        return
    backup = ruta_reporte.with_name(f"{ruta_reporte.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}{ruta_reporte.suffix}")
    shutil.copy2(ruta_reporte, backup)
    ruta_reporte.unlink()
    log(f"Reporte anterior respaldado en {backup.name}")


def guardar_captura_error(page: Page, config: dict[str, Any], valor: str) -> str:
    carpeta = BASE_DIR / str(config.get("carpeta_capturas", "capturas_errores"))
    carpeta.mkdir(parents=True, exist_ok=True)
    limpio = re.sub(r"[^0-9A-Za-z_-]+", "_", valor) or "sin_valor"
    ruta = carpeta / f"error_{limpio}_{datetime.now():%Y%m%d_%H%M%S}.png"
    try:
        page.screenshot(path=str(ruta), full_page=True)
        return ruta.name
    except Exception as exc:
        return f"No se pudo guardar captura: {exc}"


def cerrar_asistente_si_existe(page: Page) -> None:
    try:
        page.evaluate(
            """() => {
                const visible = el => {
                    const r = el.getBoundingClientRect();
                    const s = getComputedStyle(el);
                    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
                };
                const normalizar = texto => (texto || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toUpperCase();
                const candidatos = Array.from(document.querySelectorAll('aside, section, div'))
                    .filter(visible)
                    .filter(el => {
                        const r = el.getBoundingClientRect();
                        const texto = normalizar(el.innerText || el.textContent || '');
                        return r.left < 450 && r.width >= 250
                            && texto.includes('ASISTENTE')
                            && (texto.includes('AICONTA') || texto.includes('ASK AI') || texto.includes('TOKENS USADOS'));
                    })
                    .sort((a, b) => b.getBoundingClientRect().height - a.getBoundingClientRect().height);
                const panel = candidatos[0];
                if (!panel) return false;
                const rect = panel.getBoundingClientRect();
                const cerrar = Array.from(panel.querySelectorAll('button, a, span, i, svg'))
                    .filter(visible)
                    .find(el => {
                        const r = el.getBoundingClientRect();
                        const texto = normalizar(el.innerText || el.textContent || el.title || el.getAttribute('aria-label') || '');
                        return r.top <= rect.top + 70 && r.left <= rect.left + 80
                            && (texto.includes('CERRAR') || texto.includes('CLOSE') || (el.innerText || el.textContent || '').trim() === 'X' || (el.innerText || el.textContent || '').trim() === '×');
                    });
                if (cerrar) {
                    cerrar.click();
                    return true;
                }
                return false;
            }"""
        )
    except Exception:
        pass


def esperar_carga(page: Page, config: dict[str, Any], extra_ms: int = 0) -> None:
    espera = int(config["navegador"].get("esperar_despues_de_click_ms", 800)) + extra_ms
    page.wait_for_timeout(espera)
    try:
        page.wait_for_load_state("networkidle", timeout=6000)
    except PlaywrightTimeoutError:
        pass
    try:
        page.locator("text=/Cargando|Procesando|Espere/i").first.wait_for(state="hidden", timeout=12000)
    except Exception:
        pass
    cerrar_asistente_si_existe(page)


def normalizar_js() -> str:
    return """texto => (texto || '')
        .normalize('NFD')
        .replace(/[\\u0300-\\u036f]/g, '')
        .toUpperCase()
        .replace(/[^A-Z0-9 ]+/g, ' ')
        .replace(/\\s+/g, ' ')
        .trim()"""


def listado_disponible(page: Page) -> bool:
    try:
        return bool(
            page.evaluate(
                """() => Array.from(document.querySelectorAll('input'))
                    .some(input => ((input.getAttribute('placeholder') || '') + ' ' + (input.name || '') + ' ' + (input.id || ''))
                    .toUpperCase().includes('BUSCAR'))"""
            )
        )
    except Exception:
        return False


def navegar(page: Page, url: str, config: dict[str, Any]) -> None:
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=min(int(config["navegador"]["timeout_ms"]), 15000))
    except Exception as exc:
        log(f"No se pudo navegar inmediatamente a {url}: {type(exc).__name__}: {exc}")
    esperar_carga(page, config)


def seleccionar_pagina_inicial(contexto: BrowserContext) -> Page:
    for pagina in contexto.pages:
        if "/persona/lista" in pagina.url:
            return pagina
    return contexto.pages[-1] if contexto.pages else contexto.new_page()


def maximizar_ventana_edge(contexto: BrowserContext, page: Page) -> None:
    try:
        page.bring_to_front()
        sesion = contexto.new_cdp_session(page)
        ventana = sesion.send("Browser.getWindowForTarget")
        sesion.send(
            "Browser.setWindowBounds",
            {"windowId": ventana["windowId"], "bounds": {"windowState": "maximized"}},
        )
        page.wait_for_timeout(500)
    except Exception as exc:
        log(f"No se pudo maximizar el navegador automaticamente: {exc}")


def esperar_listado_personas(contexto: BrowserContext, page: Page, config: dict[str, Any]) -> Page:
    limite = int(config.get("esperar_login_manual_segundos", 300))
    log("Inicia sesion si hace falta y deja abierto el LISTADO de Personas.")
    for segundo in range(limite):
        for pagina in contexto.pages or [page]:
            if listado_disponible(pagina):
                pagina.bring_to_front()
                maximizar_ventana_edge(contexto, pagina)
                log(f"Listado detectado en: {pagina.url}")
                return pagina
        if segundo and segundo % 15 == 0:
            urls = " | ".join(p.url for p in contexto.pages if p.url)
            log(f"Esperando listado de Personas... quedan {limite - segundo} segundos. Paginas: {urls}")
        page.wait_for_timeout(1000)
    raise PantallaNoEncontradaError("No se detecto el listado de Personas.")


def locator_visible(page: Page, selectores: list[str]):
    for selector in selectores:
        try:
            locator = page.locator(selector).first
            if locator.count() and locator.is_visible(timeout=1000):
                return locator
        except Exception:
            continue
    return None


def buscar_en_tabla(page: Page, valor: str, config: dict[str, Any]) -> None:
    campo = locator_visible(page, list(config["selectores"].get("campo_busqueda", [])))
    if campo is None:
        raise PantallaNoEncontradaError("No se encontro el campo Buscar en tabla.")
    campo.fill(valor)
    boton = locator_visible(page, list(config["selectores"].get("boton_buscar", [])))
    if boton is None:
        raise PantallaNoEncontradaError("No se encontro el icono de busqueda de la tabla.")
    boton.click(timeout=5000)
    esperar_carga(page, config, extra_ms=1200)

    campo_confirmacion = locator_visible(page, list(config["selectores"].get("campo_busqueda", [])))
    if campo_confirmacion is None:
        raise PantallaNoEncontradaError("El campo de busqueda desaparecio despues de buscar.")
    valor_confirmado = campo_confirmacion.input_value(timeout=3000)
    if limpiar_texto_busqueda(valor_confirmado) != limpiar_texto_busqueda(valor):
        raise PantallaNoEncontradaError(
            "iConta no conservo el nombre en el campo de busqueda; no se evaluaran resultados sin filtrar."
        )


def abrir_edicion_desde_tabla(page: Page, valor: str, config: dict[str, Any]) -> dict[str, Any]:
    info = page.evaluate(
        """({ valor, normalizarCodigo }) => {
            const normalizar = eval(normalizarCodigo);
            const buscado = normalizar(valor);
            const tokens = buscado.split(' ').filter(t => t.length > 1);
            const visible = el => {
                const r = el.getBoundingClientRect();
                const s = getComputedStyle(el);
                return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
            };
            const puntuar = texto => {
                if (!buscado) return 0;
                if (texto.includes(buscado)) return 1;
                if (!tokens.length) return 0;
                const encontrados = tokens.filter(token => texto.includes(token)).length;
                return encontrados / tokens.length;
            };
            const filas = Array.from(document.querySelectorAll('tr, [role="row"], .table-row, li'))
                .filter(visible)
                .map((el, indice) => {
                    const texto = normalizar(el.innerText || el.textContent || '');
                    return { el, indice, texto, score: puntuar(texto) };
                })
                .filter(item => item.score >= 0.5)
                .sort((a, b) => b.score - a.score || a.indice - b.indice);
            if (!filas.length) {
                return { estado: 'no_encontrado', detalle: 'No aparecio una fila con nombre parecido.' };
            }
            const filaElegida = filas[0];
            const segunda = filas[1];
            const exacta = filaElegida.score >= 0.98 || filaElegida.texto.includes(buscado);
            const diferenciaSegura = !segunda || (filaElegida.score - segunda.score >= 0.20) || segunda.score < 0.70;
            if (filas.length > 1 && !exacta && !diferenciaSegura) {
                return {
                    estado: 'multiples',
                    detalle: `Hay ${filas.length} coincidencias parecidas. Mejor score=${filaElegida.score.toFixed(2)}, segundo=${segunda.score.toFixed(2)}.`,
                    coincidencias: filas.slice(0, 5).map(item => item.texto)
                };
            }
            const fila = filaElegida.el;
            const controles = Array.from(fila.querySelectorAll('a, button, [role="button"], i, span'))
                .filter(visible);
            const editar = controles.find(el => {
                const texto = normalizar([
                    el.innerText,
                    el.textContent,
                    el.title,
                    el.getAttribute('aria-label'),
                    el.getAttribute('class')
                ].filter(Boolean).join(' '));
                return texto.includes('EDITAR') || texto.includes('PENCIL') || texto.includes('FA EDIT') || texto.includes('BI PENCIL');
            }) || controles.filter(el => ['A', 'BUTTON'].includes(el.tagName)).pop();
            if (!editar) {
                return {
                    estado: 'sin_boton',
                    detalle: 'Se encontro una fila coincidente, pero no un boton editar visible.',
                    coincidencias: [filaElegida.texto]
                };
            }
            const clic = editar.closest('a, button, [role="button"]') || editar;
            clic.scrollIntoView({ block: 'center', inline: 'center' });
            const r = clic.getBoundingClientRect();
            return {
                estado: 'ok',
                detalle: `Coincidencia seleccionada con score ${filaElegida.score.toFixed(2)}.`,
                x: r.left + r.width / 2,
                y: r.top + r.height / 2
            };
        }""",
        {"valor": valor, "normalizarCodigo": normalizar_js()},
    )
    if not info or info.get("estado") != "ok":
        return info or {"estado": "no_encontrado", "detalle": "No se pudo evaluar el listado."}
    try:
        page.mouse.click(float(info["x"]), float(info["y"]))
        esperar_carga(page, config, extra_ms=1800)
        return info
    except Exception as exc:
        return {"estado": "error_entrar", "detalle": f"{type(exc).__name__}: {exc}"}


def abrir_seccion_si_existe(page: Page, textos: list[str]) -> None:
    for texto in textos:
        try:
            locator = page.get_by_text(re.compile(re.escape(texto), re.IGNORECASE)).first
            if locator.count() and locator.is_visible(timeout=700):
                locator.click(timeout=1500)
                page.wait_for_timeout(400)
                return
        except Exception:
            continue


def activar_datos_basicos(page: Page) -> None:
    try:
        tab = page.get_by_text(re.compile(r"^\s*Datos Básicos\s*$|^\s*Datos Basicos\s*$", re.IGNORECASE)).first
        if tab.count() and tab.is_visible(timeout=1000):
            tab.click(timeout=2000)
            page.wait_for_timeout(500)
            cerrar_asistente_si_existe(page)
    except Exception:
        pass


def fijar_booleano_por_texto(page: Page, etiquetas: list[str], deseado: bool) -> bool:
    resultado = page.evaluate(
        """({ etiquetas, deseado, normalizarCodigo }) => {
            const normalizar = eval(normalizarCodigo);
            const etiquetasNorm = etiquetas.map(normalizar);
            const visible = el => {
                const r = el.getBoundingClientRect();
                const s = getComputedStyle(el);
                return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
            };
            const textoEtiqueta = el => normalizar(el.innerText || el.textContent || '');
            const textoControl = el => normalizar([
                el.innerText, el.textContent, el.title, el.getAttribute('aria-label'),
                el.name, el.id, el.getAttribute('class')
            ].filter(Boolean).join(' '));
            const estado = control => {
                if (control.tagName === 'INPUT') return !!control.checked;
                const aria = control.getAttribute('aria-checked');
                if (aria !== null) return aria === 'true';
                const texto = textoControl(control);
                return texto.includes('ACTIVO') || texto.includes('ON') || control.classList.contains('active') || control.classList.contains('checked');
            };
            const setDirecto = control => {
                if (control.tagName === 'INPUT') {
                    if (control.type === 'checkbox' || control.type === 'radio') {
                        if (!!control.checked !== !!deseado) {
                            try { control.click(); } catch (e) {}
                        }
                        if (!!control.checked !== !!deseado) {
                            control.checked = !!deseado;
                            control.dispatchEvent(new Event('input', { bubbles: true }));
                            control.dispatchEvent(new Event('change', { bubbles: true }));
                        }
                        return true;
                    }
                }
                if (estado(control) !== !!deseado) control.click();
                return true;
            };
            const buscarControl = anchor => {
                if (anchor.tagName === 'LABEL' && anchor.getAttribute('for')) {
                    const asociado = document.getElementById(anchor.getAttribute('for'));
                    if (asociado) return asociado;
                }
                const selector = 'input[type="checkbox"], input[type="radio"], [role="switch"], .custom-control-input, .form-check-input';
                const dentro = anchor.querySelector(selector);
                if (dentro) return dentro;
                let actual = anchor.parentElement;
                for (let i = 0; i < 4 && actual; i += 1, actual = actual.parentElement) {
                    const controles = Array.from(actual.querySelectorAll(selector));
                    if (controles.length === 1) return controles[0];
                    if (controles.length > 1) {
                        const rectAnchor = anchor.getBoundingClientRect();
                        return controles.sort((a, b) => {
                            const ra = a.getBoundingClientRect(), rb = b.getBoundingClientRect();
                            const da = Math.abs(ra.top - rectAnchor.top) + Math.abs(ra.left - rectAnchor.left);
                            const db = Math.abs(rb.top - rectAnchor.top) + Math.abs(rb.left - rectAnchor.left);
                            return da - db;
                        })[0];
                    }
                }
                return null;
            };
            const anchors = Array.from(document.querySelectorAll('label, span, p, strong'))
                .filter(visible)
                .map((el, indice) => ({ el, indice, texto: textoEtiqueta(el) }))
                .filter(item => etiquetasNorm.some(et => item.texto === et || item.texto.includes(et)))
                .sort((a, b) => {
                    const ae = etiquetasNorm.some(et => a.texto === et) ? 0 : 1;
                    const be = etiquetasNorm.some(et => b.texto === et) ? 0 : 1;
                    return ae - be || a.indice - b.indice;
                });
            const exactos = anchors.filter(item => etiquetasNorm.some(et => item.texto === et));
            const candidatos = exactos.length ? exactos : anchors.slice(0, 1);
            const controlesProcesados = new Set();
            let encontrados = 0;
            let todosCorrectos = true;
            for (const item of candidatos) {
                const anchor = item.el;
                const control = buscarControl(anchor);
                if (!control || controlesProcesados.has(control)) continue;
                controlesProcesados.add(control);
                encontrados += 1;
                control.scrollIntoView({ block: 'center', inline: 'center' });
                setDirecto(control);
                todosCorrectos = todosCorrectos && estado(control) === !!deseado;
            }
            return { ok: encontrados > 0 && todosCorrectos, encontrados };
        }""",
        {"etiquetas": etiquetas, "deseado": deseado, "normalizarCodigo": normalizar_js()},
    )
    return bool(resultado and resultado.get("ok"))


def seleccionar_retencion_renta(page: Page, prefijo: str, config: dict[str, Any]) -> bool:
    page.wait_for_timeout(800)
    cerrar_asistente_si_existe(page)
    resultado = page.evaluate(
        """({ etiquetas, prefijo, normalizarCodigo }) => {
            const normalizar = eval(normalizarCodigo);
            const etiquetasNorm = etiquetas.map(normalizar);
            const prefijoNorm = normalizar(prefijo);
            const visible = el => {
                const r = el.getBoundingClientRect();
                const s = getComputedStyle(el);
                return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
            };
            const texto = el => normalizar(el.innerText || el.textContent || '');
            const anchors = Array.from(document.querySelectorAll('label, span, p, strong'))
                .filter(visible)
                .filter(el => etiquetasNorm.some(et => texto(el) === et || texto(el).includes(et)))
                .sort((a, b) => {
                    const ae = etiquetasNorm.some(et => texto(a) === et) ? 0 : 1;
                    const be = etiquetasNorm.some(et => texto(b) === et) ? 0 : 1;
                    return ae - be;
                });
            const elegirSelect = select => {
                const opciones = Array.from(select.options || []);
                const opcion = opciones.find(op => normalizar(op.textContent || op.value).startsWith(prefijoNorm))
                    || opciones.find(op => normalizar(op.textContent || op.value).includes(prefijoNorm));
                if (!opcion) return false;
                select.value = opcion.value;
                select.dispatchEvent(new Event('input', { bubbles: true }));
                select.dispatchEvent(new Event('change', { bubbles: true }));
                return true;
            };
            for (const anchor of anchors) {
                if (anchor.tagName === 'LABEL' && anchor.getAttribute('for')) {
                    const asociado = document.getElementById(anchor.getAttribute('for'));
                    if (asociado && asociado.tagName === 'SELECT' && elegirSelect(asociado)) return { ok: true, modo: 'select-for' };
                }
                let actual = anchor.parentElement;
                for (let i = 0; i < 4 && actual; i += 1, actual = actual.parentElement) {
                    const select = Array.from(actual.querySelectorAll('select')).find(visible);
                    if (select && elegirSelect(select)) return { ok: true, modo: 'select-cercano' };
                }
            }
            const selectsGlobales = Array.from(document.querySelectorAll('select')).filter(visible);
            for (const select of selectsGlobales) {
                if (elegirSelect(select)) return { ok: true, modo: 'select-global' };
            }
            return { ok: false };
        }""",
        {
            "etiquetas": ["Retencion Renta", "Retención Renta", "Ret. Renta", "Retencion Fuente", "Retención Fuente"],
            "prefijo": prefijo,
            "normalizarCodigo": normalizar_js(),
        },
    )
    if resultado and resultado.get("ok"):
        return True

    # Fallback para combos custom: abrir el control, escribir 314D y escoger una opcion visible.
    info = page.evaluate(
        """({ etiquetas, prefijo, normalizarCodigo }) => {
            const normalizar = eval(normalizarCodigo);
            const etiquetasNorm = etiquetas.map(normalizar);
            const prefijoNorm = normalizar(prefijo);
            const visible = el => {
                const r = el.getBoundingClientRect();
                const s = getComputedStyle(el);
                return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
            };
            const texto = el => normalizar(el.innerText || el.textContent || '');
            const anchors = Array.from(document.querySelectorAll('label, span, p, strong'))
                .filter(visible)
                .filter(el => etiquetasNorm.some(et => texto(el) === et || texto(el).includes(et)))
                .sort((a, b) => {
                    const ae = etiquetasNorm.some(et => texto(a) === et) ? 0 : 1;
                    const be = etiquetasNorm.some(et => texto(b) === et) ? 0 : 1;
                    return ae - be;
                });
            for (const anchor of anchors) {
                let actual = anchor.parentElement;
                for (let i = 0; i < 4 && actual; i += 1, actual = actual.parentElement) {
                    const control = Array.from(actual.querySelectorAll('input, .select2-selection, .ng-select, [role="combobox"], button'))
                        .filter(visible)
                        .find(el => !['checkbox', 'radio'].includes((el.type || '').toLowerCase()));
                    if (control) {
                        const valor = normalizar(control.value || control.getAttribute('field-text') || control.textContent || '');
                        if (valor.startsWith(prefijoNorm)) return { yaSeleccionado: true };
                        control.scrollIntoView({ block: 'center', inline: 'center' });
                        const r = control.getBoundingClientRect();
                        return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
                    }
                }
            }
            return null;
        }""",
        {
            "etiquetas": ["Retencion Renta", "Retención Renta", "Ret. Renta", "Retencion Fuente", "Retención Fuente"],
            "prefijo": prefijo,
            "normalizarCodigo": normalizar_js(),
        },
    )
    if not info:
        return False
    if info.get("yaSeleccionado"):
        return True
    page.mouse.click(float(info["x"]), float(info["y"]))
    page.wait_for_timeout(500)
    page.keyboard.press("Control+A")
    page.keyboard.type(prefijo)
    page.wait_for_timeout(900)
    opcion = page.get_by_text(re.compile(rf"^\s*{re.escape(prefijo)}", re.IGNORECASE)).first
    if opcion.count() and opcion.is_visible(timeout=2500):
        opcion.click(timeout=3000)
        esperar_carga(page, config, extra_ms=500)
        return True
    return False


def configurar_cliente(page: Page, config: dict[str, Any]) -> None:
    cerrar_asistente_si_existe(page)
    activar_datos_basicos(page)
    abrir_seccion_si_existe(page, ["Cliente", "Cliente/Proveedor"])
    if not fijar_booleano_por_texto(page, ["¿Es Cliente?", "Es Cliente", "Cliente"], True):
        raise ClienteError("No se encontro el control para marcar Cliente.")


def configurar_proveedor(page: Page, config: dict[str, Any]) -> None:
    automatizacion = config["automatizacion_personas"]
    cerrar_asistente_si_existe(page)
    activar_datos_basicos(page)
    abrir_seccion_si_existe(page, ["Proveedor", "Cliente/Proveedor", "Retenciones"])
    controles = [
        (["¿Es Proveedor?", "Es Proveedor", "Proveedor"], True, "¿Es Proveedor?"),
        (["Es Sujeto de Retención", "Sujeto de Retención", "¿Es Sujeto de Retención?"], True, "Es Sujeto de Retención"),
        (["Aplica Ret. IVA Bienes", "Aplica Ret IVA Bienes", "Ret. IVA Bienes"], False, "Aplica Ret. IVA Bienes"),
        (["Aplica Ret. IVA Servicios", "Aplica Ret IVA Servicios", "Ret. IVA Servicios"], False, "Aplica Ret. IVA Servicios"),
        (["Aplica Ret. Fuente", "Aplica Ret Fuente", "Ret. Fuente"], True, "Aplica Ret. Fuente"),
        (["¿Registra información bancaria?", "Registra informacion bancaria", "Información bancaria"], False, "Registra información bancaria"),
    ]
    for etiquetas, deseado, nombre in controles:
        if not fijar_booleano_por_texto(page, etiquetas, deseado):
            raise ProveedorError(f"No se encontro el control '{nombre}'.")
        page.wait_for_timeout(250)

    prefijo = str(automatizacion.get("retencion_renta_prefijo") or "314D")
    if not seleccionar_retencion_renta(page, prefijo, config):
        raise ProveedorError(f"No se pudo seleccionar Retención Renta que empiece con '{prefijo}'.")


def abrir_datos_adicionales(page: Page, config: dict[str, Any]) -> None:
    tab = page.get_by_text(re.compile(r"^\s*Datos Adicionales\s*$", re.IGNORECASE)).first
    if not tab.count() or not tab.is_visible(timeout=1500):
        raise DatosAdicionalesError("No se encontro la pestaña Datos Adicionales.")
    tab.click(timeout=3000)
    esperar_carga(page, config, extra_ms=500)


def campos_texto_fila_dato_adicional(fila) -> list[Any]:
    inputs = fila.locator(
        "input:not([type='checkbox']):not([type='radio']):not([type='hidden']):not([id$='__virtual'])"
    )
    campos = []
    for indice in range(inputs.count()):
        campo = inputs.nth(indice)
        try:
            if campo.is_visible(timeout=500):
                campos.append(campo)
        except Exception:
            continue
    return campos


def encontrar_fila_dato_adicional(page: Page, detalle: str, permitir_vacia: bool = False):
    filas = page.locator("table tbody tr")
    fila_vacia = None
    for indice in range(filas.count()):
        fila = filas.nth(indice)
        try:
            if not fila.is_visible(timeout=500):
                continue
        except Exception:
            continue
        campos = campos_texto_fila_dato_adicional(fila)
        if len(campos) < 2:
            continue
        valor_detalle = normalizar_valor(campos[0].input_value(timeout=1000))
        if normalizar_texto(valor_detalle) == normalizar_texto(detalle):
            return fila
        if permitir_vacia and not valor_detalle and fila_vacia is None:
            fila_vacia = fila
    return fila_vacia


def configurar_dato_adicional(page: Page, config: dict[str, Any]) -> None:
    datos = config["automatizacion_personas"].get("dato_adicional", {})
    if not bool(datos.get("habilitado", True)):
        return

    detalle = normalizar_valor(datos.get("detalle") or "DATOS ADICIONALES")
    valor = normalizar_valor(datos.get("valor") or "000")
    activo = bool(datos.get("activo", True))
    if not detalle:
        raise DatosAdicionalesError("El detalle del dato adicional esta vacio en config.yaml.")

    abrir_datos_adicionales(page, config)
    fila = encontrar_fila_dato_adicional(page, detalle)
    if fila is None:
        boton = page.get_by_text(re.compile(r"^\s*Agregar Dato Adicional\s*$", re.IGNORECASE)).first
        if not boton.count() or not boton.is_visible(timeout=1500):
            raise DatosAdicionalesError("No se encontro el boton Agregar Dato Adicional.")
        boton.click(timeout=3000)
        esperar_carga(page, config, extra_ms=500)
        fila = encontrar_fila_dato_adicional(page, detalle, permitir_vacia=True)
        if fila is None:
            raise DatosAdicionalesError("iConta no creo una fila editable para el dato adicional.")

    campos = campos_texto_fila_dato_adicional(fila)
    if len(campos) < 2:
        raise DatosAdicionalesError("La fila no contiene los campos Detalle y Valor.")
    if normalizar_texto(campos[0].input_value(timeout=1000)) != normalizar_texto(detalle):
        campos[0].fill(detalle)
        campos[0].press("Tab")
        page.wait_for_timeout(400)

    fila = encontrar_fila_dato_adicional(page, detalle)
    if fila is None:
        raise DatosAdicionalesError("No se pudo confirmar el Detalle del dato adicional.")
    campos = campos_texto_fila_dato_adicional(fila)
    if len(campos) < 2:
        raise DatosAdicionalesError("La fila perdio el campo Valor despues de actualizar el Detalle.")
    if normalizar_valor(campos[1].input_value(timeout=1000)) != valor:
        campos[1].fill(valor)
        campos[1].press("Tab")
        page.wait_for_timeout(400)

    fila = encontrar_fila_dato_adicional(page, detalle)
    if fila is None:
        raise DatosAdicionalesError("No se encontro la fila al configurar Activo.")
    checkbox = fila.locator("input[type='checkbox']")
    if not checkbox.count():
        raise DatosAdicionalesError("La fila no contiene el control Activo.")
    control_activo = checkbox.first
    if control_activo.is_checked() != activo:
        control_activo.evaluate("(el, deseado) => { if (el.checked !== deseado) el.click(); }", activo)
        page.wait_for_timeout(400)

    fila = encontrar_fila_dato_adicional(page, detalle)
    if fila is None:
        raise DatosAdicionalesError("No se pudo verificar la fila de Datos Adicionales.")
    campos = campos_texto_fila_dato_adicional(fila)
    checkbox = fila.locator("input[type='checkbox']")
    if (
        len(campos) < 2
        or normalizar_texto(campos[0].input_value(timeout=1000)) != normalizar_texto(detalle)
        or normalizar_valor(campos[1].input_value(timeout=1000)) != valor
        or not checkbox.count()
        or checkbox.first.is_checked() != activo
    ):
        raise DatosAdicionalesError("La verificacion final del dato adicional no coincide con la configuracion.")


def guardar_formulario(page: Page, config: dict[str, Any]) -> None:
    boton = locator_visible(page, list(config["selectores"].get("boton_guardar", [])))
    if boton is not None:
        boton.scroll_into_view_if_needed(timeout=3000)
        boton.click(timeout=5000)
    else:
        info = page.evaluate(
            """({ normalizarCodigo }) => {
                const normalizar = eval(normalizarCodigo);
                const visible = el => {
                    const r = el.getBoundingClientRect();
                    const s = getComputedStyle(el);
                    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none';
                };
                const candidatos = Array.from(document.querySelectorAll('button, input[type="submit"], input[type="button"], a, [role="button"]'))
                    .filter(visible)
                    .filter(el => normalizar(el.innerText || el.value || el.title || el.getAttribute('aria-label') || '').includes('GUARDAR')
                        || normalizar(el.innerText || el.value || el.title || el.getAttribute('aria-label') || '').includes('GRABAR'))
                    .sort((a, b) => b.getBoundingClientRect().top - a.getBoundingClientRect().top);
                const boton = candidatos[0];
                if (!boton) return null;
                boton.scrollIntoView({ block: 'center', inline: 'center' });
                const r = boton.getBoundingClientRect();
                return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
            }""",
            {"normalizarCodigo": normalizar_js()},
        )
        if not info:
            raise GuardadoError("No se encontro el boton Guardar.")
        page.mouse.click(float(info["x"]), float(info["y"]))

    try:
        error = locator_visible(page, list(config["selectores"].get("mensaje_error_guardado", [])))
        if error is not None:
            texto = error.inner_text(timeout=1500)
            raise GuardadoError(f"iConta mostro error al guardar: {texto}")
    except GuardadoError:
        raise
    except Exception:
        pass

    try:
        for selector in config["selectores"].get("mensaje_guardado", []):
            try:
                page.locator(selector).first.wait_for(state="visible", timeout=12000)
                esperar_carga(page, config, extra_ms=1000)
                return
            except Exception:
                continue
        esperar_carga(page, config, extra_ms=3500)
    except Exception as exc:
        if navegador_cerrado(exc):
            raise NavegadorCerradoError("Edge se cerro mientras se confirmaba el guardado.") from exc
        raise GuardadoError(f"No se pudo confirmar el guardado: {exc}") from exc


def procesar_registro(page: Page, config: dict[str, Any], registro: RegistroBusqueda) -> dict[str, str]:
    url_listado = str(config.get("url_busqueda_registros") or "https://sistema.iconta.ec/persona/lista")
    if not listado_disponible(page):
        navegar(page, url_listado, config)
    if not listado_disponible(page):
        raise PantallaNoEncontradaError("No esta visible el listado de Personas.")

    buscar_en_tabla(page, registro.nombre_limpio, config)
    decision = abrir_edicion_desde_tabla(page, registro.nombre_limpio, config)
    estado_decision = str(decision.get("estado", "no_encontrado"))
    detalle_decision = str(decision.get("detalle", ""))
    if estado_decision == "no_encontrado":
        captura = guardar_captura_error(page, config, registro.nombre_limpio)
        return crear_resultado(
            registro,
            ESTADO_NO_ENCONTRADO_NOMBRE,
            detalle_decision or "No aparecio ningun resultado para el nombre buscado.",
            captura,
        )
    if estado_decision == "multiples":
        captura = guardar_captura_error(page, config, registro.nombre_limpio)
        return crear_resultado(
            registro,
            ESTADO_MULTIPLES_COINCIDENCIAS,
            detalle_decision,
            captura,
        )
    if estado_decision == "sin_boton":
        captura = guardar_captura_error(page, config, registro.nombre_limpio)
        return crear_resultado(
            registro,
            ESTADO_SIN_BOTON_EDITAR,
            detalle_decision,
            captura,
        )
    if estado_decision == "error_entrar":
        captura = guardar_captura_error(page, config, registro.nombre_limpio)
        return crear_resultado(
            registro,
            ESTADO_ERROR_ENTRAR_EDITAR,
            detalle_decision,
            captura,
        )

    esperar_carga(page, config, extra_ms=1500)
    try:
        configurar_cliente(page, config)
    except Exception as exc:
        if isinstance(exc, ClienteError):
            raise
        raise ClienteError(str(exc)) from exc

    try:
        configurar_proveedor(page, config)
    except Exception as exc:
        if isinstance(exc, ProveedorError):
            raise
        raise ProveedorError(str(exc)) from exc

    try:
        configurar_dato_adicional(page, config)
    except Exception as exc:
        if isinstance(exc, DatosAdicionalesError):
            raise
        raise DatosAdicionalesError(str(exc)) from exc

    try:
        guardar_formulario(page, config)
    except Exception as exc:
        if isinstance(exc, GuardadoError):
            raise
        raise GuardadoError(str(exc)) from exc

    navegar(page, url_listado, config)
    return crear_resultado(
        registro,
        ESTADO_OK,
        "Actualizado en iConta como Cliente y Proveedor; retenciones y dato adicional configurados; formulario guardado.",
    )


def ejecutar_bot(config: dict[str, Any], registros: list[RegistroBusqueda]) -> list[dict[str, str]]:
    if bool(config.get("reanudacion", True)):
        resultados = cargar_resultados_previos(config)
        registros = filtrar_pendientes(registros, resultados)
    else:
        resultados = []
        log("Reanudacion desactivada: se procesara desde el inicio.")

    log(f"Total de registros a procesar: {len(registros)}")
    if not registros:
        log("No quedan registros pendientes por procesar.")
        return resultados

    errores_seguidos = 0
    navegador_interrumpido = False
    max_errores = int(config.get("detener_si_errores_seguidos", 3))
    intentos_por_registro = max(1, int(config.get("intentos_por_registro", 2)))

    with sync_playwright() as playwright:
        perfil = BASE_DIR / str(config.get("perfil_navegador", "perfil_playwright"))
        opciones_navegador: dict[str, Any] = {
            "user_data_dir": str(perfil),
            "headless": bool(config["navegador"].get("headless", False)),
            "slow_mo": int(config["navegador"].get("slow_mo_ms", 150)),
            "chromium_sandbox": bool(config["navegador"].get("chromium_sandbox", True)),
            "viewport": None,
            "args": ["--window-position=0,0", "--start-maximized"],
        }
        ruta_ejecutable = str(config["navegador"].get("ruta_ejecutable") or "").strip()
        canal = str(config["navegador"].get("canal") or "").strip()
        if ruta_ejecutable:
            opciones_navegador["executable_path"] = ruta_ejecutable
        elif canal:
            opciones_navegador["channel"] = canal

        log(f"Lanzando navegador: canal={canal or '(sin canal)'}")
        contexto = playwright.chromium.launch_persistent_context(**opciones_navegador)
        page = seleccionar_pagina_inicial(contexto)
        page.set_default_timeout(int(config["navegador"]["timeout_ms"]))
        maximizar_ventana_edge(contexto, page)

        listado = str(config.get("url_busqueda_registros") or "https://sistema.iconta.ec/persona/lista")
        navegar(page, listado, config)
        page = esperar_listado_personas(contexto, page, config)

        for indice, registro in enumerate(registros, start=1):
            log(f"[{indice}/{len(registros)}] Procesando {registro.nombre_limpio}")
            resultado_guardado = False
            ultimo_detalle = ""
            for intento in range(1, intentos_por_registro + 1):
                if intento > 1:
                    log(f"{registro.nombre_limpio}: intento {intento}/{intentos_por_registro}.")
                try:
                    resultado = procesar_registro(page, config, registro)
                    agregar_resultado_y_guardar(resultados, resultado, config)
                    resultado_guardado = True
                    if resultado["estado"] in {ESTADO_OK, ESTADO_NO_ENCONTRADO_NOMBRE, ESTADO_MULTIPLES_COINCIDENCIAS, ESTADO_SIN_BOTON_EDITAR}:
                        errores_seguidos = 0
                    else:
                        errores_seguidos += 1
                    break
                except ClienteError as exc:
                    if navegador_cerrado(exc):
                        navegador_interrumpido = True
                        log(f"{registro.nombre_limpio}: Edge se cerro; el registro queda pendiente.")
                        break
                    captura = guardar_captura_error(page, config, registro.nombre_limpio)
                    ultimo_detalle = f"{exc}. Captura: {captura}"
                    estado = ESTADO_ERROR_GENERAL
                    log(f"{registro.nombre_limpio}: {estado}: {ultimo_detalle}")
                except ProveedorError as exc:
                    if navegador_cerrado(exc):
                        navegador_interrumpido = True
                        log(f"{registro.nombre_limpio}: Edge se cerro; el registro queda pendiente.")
                        break
                    captura = guardar_captura_error(page, config, registro.nombre_limpio)
                    ultimo_detalle = f"{exc}. Captura: {captura}"
                    estado = ESTADO_ERROR_GENERAL
                    log(f"{registro.nombre_limpio}: {estado}: {ultimo_detalle}")
                except GuardadoError as exc:
                    if navegador_cerrado(exc):
                        navegador_interrumpido = True
                        log(f"{registro.nombre_limpio}: Edge se cerro; el registro queda pendiente.")
                        break
                    captura = guardar_captura_error(page, config, registro.nombre_limpio)
                    ultimo_detalle = f"{exc}. Captura: {captura}"
                    estado = ESTADO_ERROR_GUARDAR
                    log(f"{registro.nombre_limpio}: {estado}: {ultimo_detalle}")
                except Exception as exc:
                    if navegador_cerrado(exc):
                        navegador_interrumpido = True
                        log(f"{registro.nombre_limpio}: Edge se cerro; el registro queda pendiente.")
                        break
                    captura = guardar_captura_error(page, config, registro.nombre_limpio)
                    ultimo_detalle = f"{type(exc).__name__}: {exc}. Captura: {captura}"
                    estado = ESTADO_ERROR_GENERAL
                    log(traceback.format_exc())
                    log(f"{registro.nombre_limpio}: {estado}: {ultimo_detalle}")

                if intento < intentos_por_registro:
                    try:
                        navegar(page, listado, config)
                    except Exception as exc:
                        log(f"No se pudo volver al listado antes del reintento: {exc}")

            if navegador_interrumpido:
                break

            if not resultado_guardado:
                agregar_resultado_y_guardar(
                    resultados,
                    crear_resultado(registro, estado, f"Se hicieron {intentos_por_registro} intento(s). {ultimo_detalle}", captura),
                    config,
                )
                errores_seguidos += 1

            try:
                navegar(page, listado, config)
            except Exception as exc:
                log(f"No se pudo volver al listado despues del registro: {exc}")
                if navegador_cerrado(exc):
                    navegador_interrumpido = True

            if navegador_interrumpido:
                break

            if max_errores > 0 and errores_seguidos >= max_errores:
                log(f"Proceso detenido: {errores_seguidos} errores seguidos.")
                break

        paginas_abiertas = []
        try:
            paginas_abiertas = [pagina for pagina in contexto.pages if not pagina.is_closed()]
        except Exception:
            pass
        if (
            not navegador_interrumpido
            and paginas_abiertas
            and bool(config.get("mantener_navegador_abierto_al_final", True))
            and not bool(config["navegador"].get("headless", False))
        ):
            log("Proceso terminado. Edge queda abierto para revisar iConta.")
            try:
                input("Presiona ENTER en esta consola para cerrar Edge y terminar el bot...")
            except EOFError:
                log("No hay consola interactiva disponible; se cerrara Edge.")
        try:
            contexto.close()
        except Exception as exc:
            if not navegador_cerrado(exc):
                raise
    return resultados


def main() -> None:
    LOG_PATH.write_text("", encoding="utf-8")
    config = cargar_configuracion()
    mostrar_configuracion(config)
    if not bool(config.get("habilitar_automatizacion", True)):
        log("Automatizacion desactivada. Cambia habilitar_automatizacion a true en config.yaml.")
        return

    reiniciar_reporte_si_corresponde(config)
    registros = cargar_registros_busqueda(config)
    if not registros:
        log("No hay nombres para procesar.")
        return

    confirmar_ejecucion(config, len(registros))
    resultados = ejecutar_bot(config, registros)
    ruta = guardar_reporte(resultados, config)
    log(f"Reporte generado: {ruta}")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        log(traceback.format_exc())
        raise
