#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════════════╗
║         ACTUALIZADOR DE PRECIOS - concentrado.xlsx                   ║
║  Tiendas: Walmart · Sam's Club · Soriana · Bodega Aurrera · Alianza  ║
╚══════════════════════════════════════════════════════════════════════╝

INSTALACIÓN (solo la primera vez):
  pip install playwright pandas openpyxl
  playwright install chromium

USO:
  python actualizar_precios.py                    # Corre todo
  python actualizar_precios.py --headless         # Sin abrir ventana del browser
  python actualizar_precios.py --reset-progress   # Reinicia desde cero
  python actualizar_precios.py --solo-alianza     # Solo actualiza Bodegas Alianza
  python actualizar_precios.py --captcha-wait 600 # Espera 10 min para pasar verificaciones
  python actualizar_precios.py --retry-tiendas walmart,sams # Reintenta tiendas guardadas

El script guarda progreso en "progreso.json".
Si lo interrumpes, al volver a correrlo continuará donde se quedó.
El resultado se guarda en "concentrado_ACTUALIZADO.xlsx".
"""

import asyncio
import json
import re
import sys
import time
import random
import argparse
import pandas as pd
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from urllib.parse import quote, quote_plus
import unicodedata

try:
    from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout
except ModuleNotFoundError:
    deps_locales = Path(__file__).resolve().parent / ".codex_deps"
    if deps_locales.exists():
        sys.path.insert(0, str(deps_locales))
        from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout
    else:
        raise

# ─────────────────────────────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────────────────────────────

EXCEL_ENTRADA  = "concentrado.xlsx"
EXCEL_SALIDA   = "concentrado_ACTUALIZADO.xlsx"
ARCHIVO_PROGRESO = "progreso.json"
CHROME_LOCAL = r"C:\Program Files\Google\Chrome\Application\chrome.exe"

# Tiempo de espera entre búsquedas (segundos)
DELAY_MIN = 0.8
DELAY_MAX = 1.6
NAV_TIMEOUT = 10_000
PRODUCT_TIMEOUT = 8_000
MAX_FALLOS_CONSECUTIVOS_TIENDA = 0  # 0 = no suspender tiendas automaticamente
MAX_VARIACION_ACTUALIZACION = 0.75
CAPTCHA_WAIT_DEFAULT = 300
MIN_COINCIDENCIA_PRODUCTO = 0.55
PALABRAS_VERIFICACION = (
    "captcha",
    "robot",
    "verifica",
    "verificacion",
    "verification",
    "comprueba",
    "humano",
    "human",
    "access denied",
    "unusual traffic",
    "cloudflare",
    "perimeterx",
    "blocked",
)

# Mapeo: nombre interno -> columna en el Excel
COLUMNAS_TIENDAS = {
    "sams":    "Sams",
    "soriana": "Soriana",
    "walmart": "walmart",
    "aurrera": "Aurrera",
    "alianza": "Alianza",
}

# ─────────────────────────────────────────────────────────────────────
# UTILIDADES
# ─────────────────────────────────────────────────────────────────────

def extraer_precio(texto: str) -> float | None:
    """Extrae un número flotante de un texto con formato de precio."""
    if not texto:
        return None
    texto = str(texto).strip()
    # Quita símbolos de moneda y espacios
    limpio = re.sub(r'[^\d.,]', '', texto)
    # Maneja formatos: 1,234.56 o 1.234,56
    if re.match(r'^\d{1,3}(,\d{3})*(\.\d+)?$', limpio):
        limpio = limpio.replace(',', '')
    elif re.match(r'^\d{1,3}(\.\d{3})*(,\d+)?$', limpio):
        limpio = limpio.replace('.', '').replace(',', '.')
    else:
        limpio = limpio.replace(',', '')
    try:
        precio = float(limpio)
        if 1 < precio < 200_000:  # Rango razonable para productos
            return precio
    except ValueError:
        pass
    return None


PATRON_PRECIO = re.compile(r'\$\s*[\d,]+(?:\.\d{1,2})?')
PALABRAS_NO_PRECIO = (
    "envio",
    "envío",
    "gratis",
    "pedido",
    "pedidos",
    "mayores",
    "compra",
    "recibe",
)
STOPWORDS_PRODUCTO = {
    "de", "del", "la", "las", "el", "los", "y", "con", "c", "ml", "lt", "lts",
}
TOKENS_CRITICOS = {
    "anejo", "reposado", "cristalino", "plata", "blanco", "blanca", "negro",
    "negra", "oscuro", "oscura", "clasico", "clasica", "especial", "extra",
    "ultra", "light", "cero", "zero", "mango", "tamarindo", "limon", "coco",
    "raspberry", "spiced", "honey", "honney", "apple", "ginger", "rojo",
    "rosa", "rosado", "ruby", "fresh", "azul", "verde", "morado",
}
TOKENS_GENERICOS_MATCH = STOPWORDS_PRODUCTO | {
    "botella", "licor", "destilado", "bebida", "tequila", "ron", "vodka",
    "whisky", "whiskey", "mezcal", "brandy", "ginebra", "cerveza", "vino",
    "refresco", "agua", "jugo", "lata",
}
PALABRAS_PAQUETE = (
    "pack", "paquete", "caja", "charola", "carton", "cartón", "six",
    "sixpack", "piezas", "pieza", "pz", "pzs", "pzas", "c/",
)


def extraer_precio_producto(texto: str, ignorar_envio: bool = True) -> float | None:
    """Extrae un precio de producto, ignorando montos de envío como $1,500."""
    if not texto:
        return None

    texto = str(texto)
    candidatos = []
    for match in PATRON_PRECIO.finditer(texto):
        precio = extraer_precio(match.group(0))
        if precio is not None:
            inicio_linea = texto.rfind("\n", 0, match.start()) + 1
            fin_linea = texto.find("\n", match.end())
            if fin_linea == -1:
                fin_linea = len(texto)

            linea = texto[inicio_linea:fin_linea].lower()
            contexto = texto[max(0, match.start() - 60):match.end() + 60].lower()
            es_monto_envio = (
                ignorar_envio
                and 1499 <= precio <= 1501
                and any(palabra in f"{linea} {contexto}" for palabra in PALABRAS_NO_PRECIO)
            )
            if es_monto_envio:
                continue

            candidatos.append(precio)

    return candidatos[-1] if candidatos else None


def normalizar_para_match(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", str(texto).lower())
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    reemplazos = {
        "honney": "honey",
        "japoneza": "japonesa",
        "wallker": "walker",
        "lawrson": "lawson",
        "agabe": "agave",
    }
    for origen, destino in reemplazos.items():
        texto = texto.replace(origen, destino)
    return texto


async def texto_body_seguro(page) -> str:
    try:
        return await page.inner_text("body", timeout=3_000)
    except Exception:
        return ""


def parece_pagina_verificacion(texto: str, url: str = "") -> bool:
    texto_norm = normalizar_para_match(f"{texto} {url}")
    return any(palabra in texto_norm for palabra in PALABRAS_VERIFICACION)


async def esperar_verificacion_manual(page, tienda: str, captcha_wait: int) -> bool:
    """Mantiene la página abierta si aparece CAPTCHA/verificación."""
    if captcha_wait <= 0:
        return False

    texto = await texto_body_seguro(page)
    if not parece_pagina_verificacion(texto, page.url):
        return False

    print(f"       🛑 {tienda:12s} → Verificación detectada")
    print(f"          Resuelve el filtro en la ventana del navegador.")
    print(f"          Presiona Enter aquí para continuar, o espera {captcha_wait} segundos.")

    try:
        await asyncio.wait_for(
            asyncio.to_thread(input, "          Enter cuando esté listo > "),
            timeout=captcha_wait,
        )
    except asyncio.TimeoutError:
        print("          Tiempo agotado; continúo con la búsqueda.")

    await asyncio.sleep(2)
    return True


def tokens_producto(texto: str) -> set[str]:
    tokens = re.findall(r"[a-z0-9]+", normalizar_para_match(texto))
    return {t for t in tokens if t not in STOPWORDS_PRODUCTO and (len(t) > 1 or t.isdigit())}


def quitar_volumenes(texto: str) -> str:
    texto_norm = normalizar_para_match(texto)
    return re.sub(r"\b\d+(?:[.,]\d+)?\s*(?:ml|mililitros?|l|lt|lts|litros?)\b", " ", texto_norm)


def numeros_clave(texto: str) -> set[str]:
    """Numeros que no son volumen: 1800, 70, 1942, 21, etc."""
    return set(re.findall(r"\b\d+\b", quitar_volumenes(texto)))


def extraer_volumenes_ml(texto: str) -> set[int]:
    texto_norm = normalizar_para_match(texto)
    volumenes = set()
    patron = re.compile(r"\b(\d+(?:[.,]\d+)?)\s*(ml|mililitros?|l|lt|lts|litros?)\b")

    for cantidad_txt, unidad in patron.findall(texto_norm):
        try:
            cantidad = float(cantidad_txt.replace(",", "."))
        except ValueError:
            continue

        if unidad.startswith("m"):
            volumenes.add(round(cantidad))
        else:
            volumenes.add(round(cantidad * 1000))

    return volumenes


def volumenes_compatibles(producto: str, candidato: str) -> bool:
    buscados = extraer_volumenes_ml(producto)
    encontrados = extraer_volumenes_ml(candidato)
    if not buscados or not encontrados:
        return True

    for esperado in buscados:
        for encontrado in encontrados:
            tolerancia = max(25, esperado * 0.05)
            if abs(esperado - encontrado) <= tolerancia:
                return True

    return False


def menciona_paquete(texto: str) -> bool:
    texto_norm = normalizar_para_match(texto)
    if any(palabra in texto_norm for palabra in PALABRAS_PAQUETE):
        return True
    return bool(re.search(r"\b\d+\s*(?:pz|pzs|pzas|piezas)\b", texto_norm))


def paquete_compatible(producto: str, candidato: str) -> bool:
    return menciona_paquete(producto) or not menciona_paquete(candidato)


def tiene_tokens_clave(producto: str, candidato: str) -> bool:
    buscados = tokens_producto(producto)
    encontrados = tokens_producto(candidato)

    numeros_buscados = numeros_clave(producto)
    if numeros_buscados and not numeros_buscados <= numeros_clave(candidato):
        return False

    criticos_buscados = buscados & TOKENS_CRITICOS
    if criticos_buscados and not criticos_buscados <= encontrados:
        return False

    fuertes = {
        token for token in buscados
        if len(token) >= 4 and token not in TOKENS_GENERICOS_MATCH and not token.isdigit()
    }
    if fuertes and not (fuertes & encontrados):
        return False

    return True


def puntuar_coincidencia(producto: str, candidato: str) -> float:
    if not volumenes_compatibles(producto, candidato):
        return 0.0
    if not paquete_compatible(producto, candidato):
        return 0.0
    if not tiene_tokens_clave(producto, candidato):
        return 0.0

    buscados = tokens_producto(producto)
    encontrados = tokens_producto(candidato)
    if not buscados or not encontrados:
        return 0.0
    base = len(buscados & encontrados) / len(buscados)
    ruido = max(0, len(encontrados - buscados) - 8) * 0.02
    return max(0.0, base - ruido)


def producto_coincide(producto: str, candidato: str, minimo: float = MIN_COINCIDENCIA_PRODUCTO) -> bool:
    return puntuar_coincidencia(producto, candidato) >= minimo


def tiendas_consultadas(datos: dict) -> set[str]:
    """Obtiene tiendas ya consultadas. En progreso legacy solo confía en precios no nulos."""
    consultadas = datos.get("consultadas")
    if isinstance(consultadas, list):
        return set(consultadas)

    precios = datos.get("precios", {})
    if isinstance(precios, dict):
        return {tienda for tienda, precio in precios.items() if precio is not None}

    return set()


def producto_completo_para_tiendas(datos: dict, tiendas: list[str]) -> bool:
    consultadas = tiendas_consultadas(datos)
    return all(tienda in consultadas for tienda in tiendas)


def cambio_sospechoso(precio_anterior, precio_nuevo: float) -> bool:
    try:
        if pd.isna(precio_anterior):
            return False

        anterior = float(precio_anterior)
        nuevo = float(precio_nuevo)
        if anterior <= 0:
            return False

        variacion = abs(nuevo - anterior) / anterior
        return variacion > MAX_VARIACION_ACTUALIZACION
    except (TypeError, ValueError):
        return False


def detectar_chrome_local() -> str | None:
    rutas = [
        CHROME_LOCAL,
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        str(Path.home() / r"AppData\Local\Google\Chrome\Application\chrome.exe"),
    ]
    for ruta in rutas:
        if Path(ruta).exists():
            return ruta
    return None


def normalizar_nombre(nombre: str) -> str:
    """Limpia el nombre del producto para usarlo como query de búsqueda."""
    nombre = str(nombre).strip()
    # Quita caracteres especiales que puedan confundir la búsqueda
    nombre = re.sub(r'["""*]', '', nombre)
    return nombre


def cargar_progreso() -> dict:
    if Path(ARCHIVO_PROGRESO).exists():
        with open(ARCHIVO_PROGRESO, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def guardar_progreso(progreso: dict):
    with open(ARCHIVO_PROGRESO, 'w', encoding='utf-8') as f:
        json.dump(progreso, f, ensure_ascii=False, indent=2)


def parsear_tiendas(texto: str | None) -> list[str]:
    if not texto:
        return []

    alias = {
        "sam": "sams",
        "samsclub": "sams",
        "sam's": "sams",
        "bodega": "aurrera",
        "bodegaaurrera": "aurrera",
        "bodega_aurrera": "aurrera",
        "bodegasalianza": "alianza",
        "bodegas_alianza": "alianza",
    }
    tiendas = []
    for parte in re.split(r"[,;\s]+", texto.lower()):
        parte = parte.strip()
        if not parte:
            continue
        tienda = alias.get(parte, parte)
        if tienda not in COLUMNAS_TIENDAS:
            raise ValueError(f"Tienda no reconocida: {parte}")
        if tienda not in tiendas:
            tiendas.append(tienda)
    return tiendas


def quitar_tiendas_del_progreso(progreso: dict, tiendas: list[str]):
    for datos in progreso.values():
        precios = datos.get("precios", {})
        if isinstance(precios, dict):
            for tienda in tiendas:
                precios.pop(tienda, None)

        consultadas = datos.get("consultadas", [])
        if isinstance(consultadas, list):
            datos["consultadas"] = [t for t in consultadas if t not in tiendas]
        datos["completado"] = False


async def extraer_precio_de_tarjetas(page, producto: str, selectores_tarjeta: list[str]) -> float | None:
    """Busca el precio solo dentro de tarjetas que coincidan con el producto."""
    mejor_precio = None
    mejor_puntaje = 0.0
    textos_vistos = set()

    for sel in selectores_tarjeta:
        tarjetas = await page.query_selector_all(sel)
        for tarjeta in tarjetas[:20]:
            texto = await tarjeta.inner_text()
            if not texto:
                continue
            texto_clave = normalizar_para_match(texto)[:500]
            if texto_clave in textos_vistos:
                continue
            textos_vistos.add(texto_clave)

            texto_norm = normalizar_para_match(texto)
            if "no disponible" in texto_norm or "sin stock" in texto_norm or "agotado" in texto_norm:
                continue

            puntaje = puntuar_coincidencia(producto, texto)
            if puntaje < MIN_COINCIDENCIA_PRODUCTO:
                continue

            precio = extraer_precio_producto(texto)
            if precio is None:
                continue

            if puntaje > mejor_puntaje:
                mejor_precio = precio
                mejor_puntaje = puntaje

    return mejor_precio


# ─────────────────────────────────────────────────────────────────────
# BUSCADORES POR TIENDA
# ─────────────────────────────────────────────────────────────────────

async def buscar_walmart(page, producto: str, captcha_wait: int = 0) -> float | None:
    """Busca precio en Walmart México."""
    try:
        producto_q = quote_plus(producto)
        url = f"https://www.walmart.com.mx/search?q={producto_q}"
        await page.goto(url, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
        await esperar_verificacion_manual(page, "Walmart", captcha_wait)
        await asyncio.sleep(random.uniform(2, 3))

        selectores_tarjeta = [
            '[data-testid="item-stack"]',
            '[data-automation-id="product"]',
            '[data-testid="product-tile"]',
            'div[data-item-id]',
            'li[class*="product"]',
            'div[class*="product"]',
        ]
        return await extraer_precio_de_tarjetas(page, producto, selectores_tarjeta)

    except PlaywrightTimeout:
        pass
    except Exception as e:
        print(f"    ⚠ Walmart error: {type(e).__name__}")
    return None


async def buscar_sams(page, producto: str, captcha_wait: int = 0) -> float | None:
    """Busca precio en Sam's Club México."""
    try:
        producto_q = quote_plus(producto)
        url = f"https://www.sams.com.mx/search?q={producto_q}"
        await page.goto(url, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
        await esperar_verificacion_manual(page, "Sams", captcha_wait)
        await asyncio.sleep(random.uniform(2, 3))

        selectores_tarjeta = [
            '[data-testid="product-card"]',
            '[data-testid="item-stack"]',
            '[data-automation-id="product"]',
            'div[class*="product-card"]',
            'li[class*="product"]',
            'div[class*="product"]',
        ]
        return await extraer_precio_de_tarjetas(page, producto, selectores_tarjeta)

    except PlaywrightTimeout:
        pass
    except Exception as e:
        print(f"    ⚠ Sam's error: {type(e).__name__}")
    return None


async def buscar_soriana(page, producto: str, captcha_wait: int = 0) -> float | None:
    """Busca precio en Soriana."""
    try:
        producto_q = quote_plus(producto)
        url = f"https://www.soriana.com/buscar?q={producto_q}&search-button"
        await page.goto(url, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
        await esperar_verificacion_manual(page, "Soriana", captcha_wait)
        await asyncio.sleep(random.uniform(2, 3))

        selectores_tarjeta = [
            '[data-testid="product-card"]',
            '.product-tile',
            '.product-item',
            '.shelf-item',
            'li[class*="product"]',
            'div[class*="product"]',
        ]
        return await extraer_precio_de_tarjetas(page, producto, selectores_tarjeta)

    except PlaywrightTimeout:
        pass
    except Exception as e:
        print(f"    ⚠ Soriana error: {type(e).__name__}")
    return None


async def buscar_aurrera(page, producto: str, captcha_wait: int = 0) -> float | None:
    """Busca precio en Bodega Aurrera."""
    try:
        producto_q = quote_plus(producto)
        url = f"https://www.bodegaaurrera.com.mx/search?q={producto_q}"
        await page.goto(url, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
        await esperar_verificacion_manual(page, "Aurrera", captcha_wait)
        await asyncio.sleep(random.uniform(2, 3))

        selectores_tarjeta = [
            '[data-testid="item-stack"]',
            '[data-automation-id="product"]',
            '[data-testid="product-tile"]',
            'div[data-item-id]',
            'li[class*="product"]',
            'div[class*="product"]',
        ]
        return await extraer_precio_de_tarjetas(page, producto, selectores_tarjeta)

    except PlaywrightTimeout:
        pass
    except Exception as e:
        print(f"    ⚠ Aurrera error: {type(e).__name__}")
    return None


def precio_desde_producto_vtex(producto_vtex: dict) -> float | None:
    """Lee el precio de venta desde la estructura pública de VTEX."""
    for item in producto_vtex.get("items", []):
        for seller in item.get("sellers", []):
            oferta = seller.get("commertialOffer", {}) or {}
            for campo in ("Price", "spotPrice", "ListPrice"):
                valor = oferta.get(campo)
                try:
                    precio = float(valor)
                except (TypeError, ValueError):
                    continue
                if precio > 1:
                    return precio
    return None


def seleccionar_producto_vtex(productos: list[dict], producto: str) -> dict | None:
    mejor_producto = None
    mejor_puntaje = 0.0

    for candidato in productos:
        texto_candidato = " ".join(
            str(parte or "")
            for parte in (
                candidato.get("productName"),
                candidato.get("brand"),
                candidato.get("description"),
            )
        )
        puntaje = puntuar_coincidencia(producto, texto_candidato)
        if puntaje > mejor_puntaje:
            mejor_producto = candidato
            mejor_puntaje = puntaje

    if mejor_producto and mejor_puntaje >= MIN_COINCIDENCIA_PRODUCTO:
        return mejor_producto

    return None


async def buscar_alianza_api(page, producto: str) -> float | None:
    """Consulta el API público de VTEX para evitar capturar banners de la página."""
    producto_path = quote(producto, safe="")
    url = (
        "https://www.bodegasalianza.com/api/catalog_system/pub/products/search/"
        f"{producto_path}?_from=0&_to=9"
    )

    try:
        response = await page.context.request.get(url, timeout=NAV_TIMEOUT)
        if not response.ok:
            return None

        productos = await response.json()
        if not isinstance(productos, list):
            return None

        candidato = seleccionar_producto_vtex(productos, producto)
        if not candidato:
            return None

        return precio_desde_producto_vtex(candidato)
    except Exception:
        return None


async def buscar_alianza(page, producto: str, captcha_wait: int = 0) -> float | None:
    """
    Busca precio en Bodegas Alianza.
    Esta tienda funciona muy bien — primero busca en su catálogo,
    luego entra al primer resultado y extrae el precio.
    """
    try:
        precio_api = await buscar_alianza_api(page, producto)
        if precio_api is not None:
            return precio_api

        producto_q = quote_plus(producto)
        url_search = f"https://www.bodegasalianza.com/busca?q={producto_q}"
        await page.goto(url_search, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
        await esperar_verificacion_manual(page, "Alianza", captcha_wait)
        await asyncio.sleep(random.uniform(2, 3))

        selectores_tarjeta = [
            'section[class*="vtex-product-summary"]',
            'article[class*="vtex-product-summary"]',
            'div[class*="vtex-product-summary"]',
            'div[class*="product-summary"]',
        ]
        for sel in selectores_tarjeta:
            tarjetas = await page.query_selector_all(sel)
            for tarjeta in tarjetas[:10]:
                texto = await tarjeta.inner_text()
                if "no disponible" in texto.lower():
                    continue
                if producto_coincide(producto, texto):
                    precio = extraer_precio_producto(texto)
                    if precio is not None:
                        return precio

        # Abrir el resultado más parecido y leer solo selectores de precio de producto.
        mejor_href = None
        mejor_puntaje = 0.0
        links = await page.query_selector_all('a[href*="/p"]')
        for link in links[:15]:
            href = await link.get_attribute("href")
            if not href:
                continue
            texto = await link.inner_text()
            puntaje = puntuar_coincidencia(producto, f"{texto} {href}")
            if puntaje > mejor_puntaje:
                mejor_href = href
                mejor_puntaje = puntaje

        if mejor_href and mejor_puntaje >= MIN_COINCIDENCIA_PRODUCTO:
            prod_url = f"https://www.bodegasalianza.com{mejor_href}" if mejor_href.startswith("/") else mejor_href
            await page.goto(prod_url, wait_until="domcontentloaded", timeout=PRODUCT_TIMEOUT)
            await esperar_verificacion_manual(page, "Alianza", captcha_wait)
            await asyncio.sleep(random.uniform(1.5, 2))

            selectores_precio_producto = [
                'span.vtex-product-price-1-x-sellingPriceValue',
                '[class*="sellingPriceValue"]',
                '[class*="sellingPrice"] [class*="currencyContainer"]',
                '[class*="sellingPrice"]',
            ]
            for sel in selectores_precio_producto:
                elementos = await page.query_selector_all(sel)
                for el in elementos[:5]:
                    texto = await el.inner_text()
                    precio = extraer_precio_producto(texto)
                    if precio is not None:
                        return precio

            body = await page.inner_text("body")
            return extraer_precio_producto(body)

    except PlaywrightTimeout:
        pass
    except Exception as e:
        print(f"    ⚠ Alianza error: {type(e).__name__}")
    return None


# ─────────────────────────────────────────────────────────────────────
# FUNCIÓN PRINCIPAL
# ─────────────────────────────────────────────────────────────────────

async def actualizar_precios(
    headless: bool = False,
    solo_alianza: bool = False,
    reset: bool = False,
    export_only: bool = False,
    captcha_wait: int = CAPTCHA_WAIT_DEFAULT,
    retry_tiendas: list[str] | None = None,
    max_fallos_tienda: int = MAX_FALLOS_CONSECUTIVOS_TIENDA,
):

    print("═" * 60)
    print("  ACTUALIZADOR DE PRECIOS - concentrado.xlsx")
    print(f"  {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    print("═" * 60)

    # Verificar que existe el Excel
    if not Path(EXCEL_ENTRADA).exists():
        print(f"\n❌ No se encontró '{EXCEL_ENTRADA}'. Asegúrate de que el archivo esté en la misma carpeta que este script.")
        return

    # Cargar datos
    df = pd.read_excel(EXCEL_ENTRADA)
    total = len(df)

    if export_only:
        print("\n📄 Modo: Solo regenerar Excel desde progreso.json\n")
        progreso = cargar_progreso()
        actualizar_excel(df, progreso)
        print(f"\n✅ Listo. Archivo guardado: {EXCEL_SALIDA}")
        return

    # Configurar tiendas a buscar
    tiendas = list(COLUMNAS_TIENDAS.keys())
    if solo_alianza:
        tiendas = ["alianza"]
        print("ℹ️  Modo: Solo Bodegas Alianza\n")

    # Cargar/resetear progreso
    if reset:
        progreso = {}
        print("\n🔄 Progreso reiniciado.\n")
    else:
        progreso = cargar_progreso()
        if retry_tiendas:
            quitar_tiendas_del_progreso(progreso, retry_tiendas)
            nombres = ", ".join(retry_tiendas)
            print(f"\n🔁 Reintentando tiendas: {nombres}\n")
        ya_procesados = sum(
            1 for datos in progreso.values()
            if producto_completo_para_tiendas(datos, tiendas)
        )
        if ya_procesados > 0:
            print(f"\n📂 Progreso cargado: {ya_procesados}/{total} productos ya procesados.")
            print("   Para reiniciar usa: python actualizar_precios.py --reset-progress\n")

    # Iniciar browser
    print(f"🌐 Iniciando navegador {'(modo invisible)' if headless else '(visible)'}...")
    captcha_wait_real = 0 if headless else max(0, captcha_wait)
    if headless and captcha_wait > 0:
        print("   ⚠ Para resolver verificaciones, ejecuta sin --headless.")
    elif captcha_wait_real > 0:
        print(f"   Si aparece verificación, la página esperará hasta {captcha_wait_real} segundos.")
        print("   Después de resolverla, presiona Enter en esta consola.\n")
    else:
        print("   Pausa por verificación desactivada.\n")

    async with async_playwright() as pw:
        launch_kwargs = {
            "headless": headless,
            "args": ["--disable-blink-features=AutomationControlled"],
        }
        chrome_local = detectar_chrome_local()
        if chrome_local:
            launch_kwargs["executable_path"] = chrome_local

        browser = await pw.chromium.launch(**launch_kwargs)
        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            locale="es-MX",
            timezone_id="America/Mexico_City",
        )

        encontrados = 0
        errores = 0
        fallos_consecutivos = {tienda: 0 for tienda in tiendas}
        tiendas_suspendidas = set()

        for idx, row in df.iterrows():
            producto = normalizar_nombre(row.get("Nombre", ""))
            if not producto or producto.lower() == "nan":
                continue

            clave = producto
            datos_previos = progreso.get(clave, {})
            precios_producto = dict(datos_previos.get("precios", {}))
            consultadas = tiendas_consultadas(datos_previos)
            pendientes = [
                tienda for tienda in tiendas
                if tienda not in consultadas and tienda not in tiendas_suspendidas
            ]

            if not pendientes:
                continue

            print(f"[{idx+1:3d}/{total}] 🔍 {producto}")

            for tienda in pendientes:
                page = await context.new_page()
                precio = None
                consulta_ok = False

                try:
                    if tienda == "walmart":
                        precio = await buscar_walmart(page, producto, captcha_wait_real)
                    elif tienda == "sams":
                        precio = await buscar_sams(page, producto, captcha_wait_real)
                    elif tienda == "soriana":
                        precio = await buscar_soriana(page, producto, captcha_wait_real)
                    elif tienda == "aurrera":
                        precio = await buscar_aurrera(page, producto, captcha_wait_real)
                    elif tienda == "alianza":
                        precio = await buscar_alianza(page, producto, captcha_wait_real)

                    consulta_ok = True
                    if precio is not None:
                        print(f"       ✅ {tienda.capitalize():12s} → ${precio:,.2f}")
                        precios_producto[tienda] = precio
                        encontrados += 1
                        fallos_consecutivos[tienda] = 0
                    else:
                        print(f"       ❌ {tienda.capitalize():12s} → No encontrado")
                        precios_producto[tienda] = None
                        fallos_consecutivos[tienda] += 1

                    if (
                        max_fallos_tienda > 0
                        and tienda != "alianza"
                        and fallos_consecutivos[tienda] >= max_fallos_tienda
                    ):
                        tiendas_suspendidas.add(tienda)
                        print(
                            f"       ⏸ {tienda.capitalize():12s} → Suspendida por "
                            f"{max_fallos_tienda} fallos seguidos"
                        )

                except Exception as e:
                    print(f"       ⚠ {tienda.capitalize():12s} → Error: {e}")
                    precios_producto[tienda] = None
                    errores += 1
                    fallos_consecutivos[tienda] += 1
                    if (
                        max_fallos_tienda > 0
                        and tienda != "alianza"
                        and fallos_consecutivos[tienda] >= max_fallos_tienda
                    ):
                        tiendas_suspendidas.add(tienda)
                        print(
                            f"       ⏸ {tienda.capitalize():12s} → Suspendida por "
                            f"{max_fallos_tienda} errores seguidos"
                        )

                finally:
                    await page.close()
                    if consulta_ok:
                        consultadas.add(tienda)
                    await asyncio.sleep(random.uniform(DELAY_MIN, DELAY_MAX))

            # Guardar progreso de este producto
            progreso[clave] = {
                "idx": int(idx),
                "precios": precios_producto,
                "consultadas": sorted(consultadas),
                "completado": all(tienda in consultadas for tienda in tiendas),
                "timestamp": datetime.now().isoformat()
            }
            guardar_progreso(progreso)

        await browser.close()

    # ─────────────────────────────────────────────────────────────────
    # ACTUALIZAR EXCEL
    # ─────────────────────────────────────────────────────────────────
    print("\n" + "═" * 60)
    print("  ACTUALIZANDO EXCEL...")
    print("═" * 60)

    actualizar_excel(df, progreso)

    print(f"\n✅ Listo. Archivo guardado: {EXCEL_SALIDA}")
    print(f"   Precios encontrados: {encontrados}")
    print(f"   Errores: {errores}")
    print("\n💡 Tip: Abre el archivo y revisa las celdas resaltadas en amarillo (precios actualizados).")


def actualizar_excel(df: pd.DataFrame, progreso: dict):
    """Actualiza el DataFrame con los precios del progreso y guarda el Excel."""

    cambios = 0
    omitidos_sospechosos = 0

    for idx, row in df.iterrows():
        producto = normalizar_nombre(row.get("Nombre", ""))
        if not producto or producto not in progreso:
            continue

        datos = progreso[producto]
        precios = datos.get("precios", {})

        for tienda, col in COLUMNAS_TIENDAS.items():
            precio_nuevo = precios.get(tienda)
            if precio_nuevo is not None and col in df.columns:
                precio_anterior = df.at[idx, col]
                if cambio_sospechoso(precio_anterior, precio_nuevo):
                    omitidos_sospechosos += 1
                    continue

                df.at[idx, col] = precio_nuevo
                if precio_anterior != precio_nuevo:
                    cambios += 1

    print(f"   Celdas actualizadas: {cambios}")
    if omitidos_sospechosos:
        print(f"   Celdas omitidas por variación sospechosa: {omitidos_sospechosos}")

    # Recalcular columna Porcentaje = (precio_día / costo) - 1
    if "precio día" in df.columns and "costo" in df.columns and "Porcentaje" in df.columns:
        def calc_pct(row):
            try:
                costo = float(row["costo"])
                precio = float(row["precio día"])
                if costo > 0:
                    return (precio / costo) - 1
            except (ValueError, TypeError):
                pass
            return row["Porcentaje"]

        df["Porcentaje"] = df.apply(calc_pct, axis=1)

    # Guardar con formato
    with pd.ExcelWriter(EXCEL_SALIDA, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Hoja1")
        ws = writer.sheets["Hoja1"]

        # Dar formato a los encabezados
        header_fill = PatternFill("solid", fgColor="2C5F8A")
        header_font = Font(bold=True, color="FFFFFF", name="Arial")
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font

        # Ajustar ancho de columnas
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 35)

        # Resaltar celdas de precios actualizados con fondo amarillo claro
        amarillo = PatternFill("solid", fgColor="FFFACD")
        columnas_precios = ["Sams", "City", "Soriana", "walmart", "zorro",
                            "Aurrera", "Alianza", "Drink depot"]

        for col_name in columnas_precios:
            if col_name in df.columns:
                col_idx = df.columns.get_loc(col_name) + 1  # 1-indexed
                for row_idx in range(2, len(df) + 2):
                    ws.cell(row=row_idx, column=col_idx).fill = amarillo

    print(f"   Excel guardado: {EXCEL_SALIDA}")


# ─────────────────────────────────────────────────────────────────────
# ENTRADA
# ─────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Actualizador de precios de competidores")
    parser.add_argument("--headless",        action="store_true", help="Correr sin abrir ventana del browser")
    parser.add_argument("--solo-alianza",    action="store_true", help="Solo buscar en Bodegas Alianza")
    parser.add_argument("--reset-progress",  action="store_true", help="Borrar progreso guardado y empezar de cero")
    parser.add_argument("--export-only",     action="store_true", help="Solo regenerar el Excel usando progreso.json")
    parser.add_argument(
        "--retry-tiendas",
        default="",
        help="Vuelve a consultar tiendas ya guardadas. Ej: walmart,sams,soriana,aurrera",
    )
    parser.add_argument(
        "--max-fallos-tienda",
        type=int,
        default=MAX_FALLOS_CONSECUTIVOS_TIENDA,
        help="Suspende una tienda despues de N fallos seguidos. 0 = nunca suspender",
    )
    parser.add_argument(
        "--captcha-wait",
        type=int,
        default=CAPTCHA_WAIT_DEFAULT,
        help="Segundos que espera para resolver CAPTCHA/verificación en modo visible",
    )
    args = parser.parse_args()
    retry_tiendas = parsear_tiendas(args.retry_tiendas)

    asyncio.run(actualizar_precios(
        headless=args.headless,
        solo_alianza=args.solo_alianza,
        reset=args.reset_progress,
        export_only=args.export_only,
        captcha_wait=args.captcha_wait,
        retry_tiendas=retry_tiendas,
        max_fallos_tienda=args.max_fallos_tienda,
    ))
