# ============================================================
#  🕷️  B2B Email Scraper v2 — Búsqueda Precisa
# ============================================================
#  INSTALACIÓN (una sola vez en PowerShell):
#    pip install requests beautifulsoup4 ddgs openpyxl lxml
# ============================================================

import re
import time
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from bs4 import BeautifulSoup
from urllib.parse import urlparse, urljoin
from datetime import datetime

# ============================================================
#  ⚙️  CONFIGURACIÓN — CAMBIA ESTO
# ============================================================

# 🎯 CLAVE: usa frases específicas del negocio, no categorías genéricas.
# Ejemplos al final de este archivo.
QUERY          = "juguetería tienda juguetes providencia santiago"
MAX_RESULTADOS = 200        # Sitios a visitar
PROFUNDIDAD    = 2         # 1=solo home, 2=home + página de contacto
PAUSA_SEGUNDOS = 3         # Segundos de pausa entre peticiones
ARCHIVO_SALIDA = rf"C:\Users\ladmin\Desktop\GMK Labs\leads_b2b_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

# ============================================================
#  🚫 BLACKLIST DE DOMINIOS (marketplaces, directorios, RRSS)
#     Agrega aquí cualquier dominio que no te sirva
# ============================================================
DOMINIOS_BLACKLIST = {
    # Marketplaces y clasificados
    'mercadolibre.cl', 'listado.mercadolibre.cl', 'yapo.cl',
    'chileautos.cl', 'trovit.cl', 'icasas.cl',
    'portalinmobiliario.com', 'toctoc.com', 'chilepropiedades.cl',
    'mundoinmobiliario.com', 'propiedades.emol.com',
    'avisos-chile.com', 'ubicar.cl',
    # Redes sociales
    'facebook.com', 'instagram.com', 'twitter.com', 'x.com',
    'linkedin.com', 'youtube.com', 'tiktok.com', 'pinterest.com',
    # Directorios de empresas
    'tuugo.cl', 'cylex.cl', 'guiaempresas.cl', 'enconline.cl',
    'emol.com', 'yellow.cl', 'paginas-amarillas.cl',
    'bebee.com', 'yelp.com', 'zoominfo.com',
    # Trabajo
    'chiletrabajos.cl', 'opcionempleo.cl', 'trabajando.com',
    'laborum.com', 'indeed.com', 'computrabajo.com',
    # Gobierno y bancos
    'sii.cl', 'bcn.cl', 'chileatiende.cl', 'bancochile.cl',
    'sitiospublicos.bancochile.cl',
    # Genéricos
    'wikipedia.org', 'google.com', 'bing.com',
    'galeriameiggs.cl',   # directorio de locatarios
}

# ✅ WHITELIST OPCIONAL: si quieres SOLO resultados de ciertos dominios
# Déjala vacía [] para no filtrar por dominio
DOMINIOS_WHITELIST = ['.cl', '.com']  # solo sitios chilenos
# Ejemplo: DOMINIOS_WHITELIST = ['.cl']  # solo sitios chilenos

# ============================================================
#  GUÍA DE QUERIES EFECTIVAS
# ============================================================
# ❌ MAL  → "venta al detalle santiago chile"   (muy genérico)
# ✅ BIEN → "tienda juguetes providencia"
# ✅ BIEN → "juguetería santiago contacto"
# ✅ BIEN → "relojería las condes"
# ✅ BIEN → "boutique ropa mujer vitacura"
# ✅ BIEN → "clínica dental miraflores contacto email"
# ✅ BIEN → "consultoría rrhh santiago empresa"
# ✅ BIEN → "librería papelería ñuñoa"
# ✅ BIEN → "ferretería maipu contacto"
#
# TRUCO: agrega "contacto" o "email" al final → mejora coincidencias
# ============================================================

# ============================================================
#  FUNCIONES
# ============================================================

PATRON_EMAIL = re.compile(
    r'[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}',
    re.IGNORECASE
)

EMAIL_BLACKLIST = {
    'example.com', 'ejemplo.com', 'tudominio.cl', 'domain.com',
    'correo.com', 'email.com', 'sentry.io', 'wixpress.com',
    'sentry-next.wixpress.com', 'yourdomain.com', 'test.com',
    'noreply.com', 'no-reply.com',
}

HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/120.0.0.0 Safari/537.36'
    ),
    'Accept-Language': 'es-CL,es;q=0.9',
}

PAGINAS_CONTACTO = [
    'contacto', 'contact', 'nosotros', 'about', 'equipo',
    'team', 'quienes-somos', 'informacion', 'info',
]


def es_dominio_valido(dominio):
    """Verifica que el dominio no esté en la blacklist y cumpla la whitelist."""
    dominio = dominio.lower()

    # Blacklist: rechazar si coincide con algún dominio bloqueado
    for bloqueado in DOMINIOS_BLACKLIST:
        if bloqueado in dominio:
            return False

    # Whitelist: si está definida, solo aceptar dominios que coincidan
    if DOMINIOS_WHITELIST:
        return any(w in dominio for w in DOMINIOS_WHITELIST)

    return True


def buscar_en_ddgs(query, max_resultados):
    """Busca con ddgs (nueva librería) y retorna URLs limpias."""
    try:
        from ddgs import DDGS
    except ImportError:
        try:
            from duckduckgo_search import DDGS
        except ImportError:
            print("❌ Instala la librería: pip install ddgs")
            return []

    urls    = []
    titulos = []
    print(f"\n🔍 Buscando: '{query}'")

    try:
        with DDGS() as ddgs:
            # Pedimos el doble para compensar los que filtremos
            resultados = list(ddgs.text(query, max_results=max_resultados * 3))
            for r in resultados:
                url    = r.get('href', '')
                titulo = r.get('title', 'Sin título')
                if not url:
                    continue
                dominio = urlparse(url).netloc.replace('www.', '')

                if not es_dominio_valido(dominio):
                    print(f"  ✗ [filtrado] {dominio}")
                    continue

                if url not in urls:
                    urls.append(url)
                    titulos.append(titulo)
                    print(f"  ✓ {titulo[:65]}")

                if len(urls) >= max_resultados:
                    break

    except Exception as e:
        print(f"  [!] Error en búsqueda: {e}")

    print(f"\n[*] {len(urls)} sitios válidos encontrados.\n")
    return urls


def obtener_html(url, timeout=8):
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout, allow_redirects=True)
        r.raise_for_status()
        r.encoding = r.apparent_encoding
        return r.text
    except Exception:
        return None


def extraer_emails(html, url_base):
    if not html:
        return set()

    emails_raw = set(PATRON_EMAIL.findall(html))

    soup = BeautifulSoup(html, 'lxml')
    for a in soup.find_all('a', href=True):
        if 'mailto:' in a['href'].lower():
            email = a['href'].replace('mailto:', '').split('?')[0].strip()
            if '@' in email:
                emails_raw.add(email)

    emails_ok = set()
    for e in emails_raw:
        e = e.lower().strip().rstrip('.')
        dom = e.split('@')[-1]
        if dom in EMAIL_BLACKLIST:
            continue
        if len(e) > 5 and '.' in dom and len(dom) > 3:
            emails_ok.add(e)

    return emails_ok


def encontrar_paginas_contacto(html, url_base):
    if not html:
        return []
    soup   = BeautifulSoup(html, 'lxml')
    dom    = urlparse(url_base).netloc
    links  = []
    for a in soup.find_all('a', href=True):
        href = a['href'].lower()
        if any(p in href for p in PAGINAS_CONTACTO):
            full = urljoin(url_base, a['href'])
            if urlparse(full).netloc == dom and full not in links:
                links.append(full)
    return links[:3]


def extraer_nombre(html, url):
    if not html:
        return urlparse(url).netloc.replace('www.', '')
    soup = BeautifulSoup(html, 'lxml')
    og   = soup.find('meta', property='og:site_name')
    if og and og.get('content'):
        return og['content'].strip()
    if soup.title and soup.title.string:
        t = soup.title.string.strip()
        for sep in [' | ', ' - ', ' – ', ' :: ', ' · ']:
            if sep in t:
                t = t.split(sep)[0].strip()
        return t[:80]
    return urlparse(url).netloc.replace('www.', '')


def procesar_sitio(url):
    dominio    = urlparse(url).netloc.replace('www.', '')
    todos      = set()
    html_home  = obtener_html(url)
    todos.update(extraer_emails(html_home, url))
    nombre     = extraer_nombre(html_home, url)

    if PROFUNDIDAD >= 2 and html_home:
        for pag in encontrar_paginas_contacto(html_home, url):
            time.sleep(0.5)
            todos.update(extraer_emails(obtener_html(pag), pag))

    return {'nombre': nombre, 'dominio': dominio, 'url': url, 'emails': sorted(todos)}


# ============================================================
#  GUARDAR EXCEL
# ============================================================

def guardar_excel(resultados, query):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Leads B2B"

    AZUL   = "1F3864"
    VERDE  = "E2EFDA"
    CELESTE = "D9E1F2"
    FW  = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    FB  = Font(name='Arial', bold=True, size=10)
    FN  = Font(name='Arial', size=10)
    CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
    IZQ = Alignment(horizontal='left',   vertical='center', wrap_text=True)

    ws.merge_cells('A1:F1')
    ws['A1'] = f'🕷️  B2B Email Scraper v2  |  "{query}"  |  {datetime.now().strftime("%d/%m/%Y %H:%M")}'
    ws['A1'].font      = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    ws['A1'].fill      = PatternFill('solid', start_color=AZUL)
    ws['A1'].alignment = CEN
    ws.row_dimensions[1].height = 30

    cols   = ['#', 'Empresa',  'Dominio', 'URL',  'Emails Encontrados',  'Cantidad']
    anchos = [5,    35,         25,         40,     55,                    10]
    for c, (col, w) in enumerate(zip(cols, anchos), 1):
        cel = ws.cell(row=2, column=c, value=col)
        cel.font = FW
        cel.fill = PatternFill('solid', start_color=AZUL)
        cel.alignment = CEN
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    ws.row_dimensions[2].height = 20

    con_emails = 0
    for i, r in enumerate(resultados, 1):
        emails_str = "; ".join(r['emails']) if r['emails'] else "—"
        qty        = len(r['emails'])
        if qty > 0:
            con_emails += 1

        bg = VERDE if qty > 0 else (CELESTE if i % 2 == 0 else 'FFFFFF')
        fill = PatternFill('solid', start_color=bg)

        for c, val in enumerate([i, r['nombre'], r['dominio'], r['url'], emails_str, qty], 1):
            cel = ws.cell(row=i+2, column=c, value=val)
            cel.fill      = fill
            cel.font      = FB if c == 2 else FN
            cel.alignment = CEN if c in [1, 6] else IZQ
            if c == 4 and val:
                cel.hyperlink = val
                cel.font = Font(name='Arial', size=10, color='0563C1', underline='single')
        ws.row_dimensions[i+2].height = 18

    fila_res = len(resultados) + 3
    ws.merge_cells(f'A{fila_res}:E{fila_res}')
    ws[f'A{fila_res}'] = f'TOTAL: {len(resultados)} sitios  |  Con emails: {con_emails}  |  Sin emails: {len(resultados)-con_emails}'
    ws[f'A{fila_res}'].font      = FB
    ws[f'A{fila_res}'].fill      = PatternFill('solid', start_color='F2F2F2')
    ws[f'A{fila_res}'].alignment = IZQ
    ws[f'F{fila_res}']           = f'=SUM(F3:F{fila_res-1})'
    ws[f'F{fila_res}'].font      = FB
    ws[f'F{fila_res}'].fill      = PatternFill('solid', start_color='F2F2F2')
    ws[f'F{fila_res}'].alignment = CEN

    # Hoja 2: solo emails
    ws2 = wb.create_sheet("Solo Emails")
    for c, h in enumerate(['Empresa', 'Email', 'Dominio'], 1):
        cel = ws2.cell(row=1, column=c, value=h)
        cel.font = FW
        cel.fill = PatternFill('solid', start_color=AZUL)
        cel.alignment = CEN
    ws2.column_dimensions['A'].width = 35
    ws2.column_dimensions['B'].width = 40
    ws2.column_dimensions['C'].width = 25
    fila2 = 2
    for r in resultados:
        for email in r['emails']:
            ws2.cell(row=fila2, column=1, value=r['nombre']).font = FN
            ws2.cell(row=fila2, column=2, value=email).font       = FN
            ws2.cell(row=fila2, column=3, value=r['dominio']).font = FN
            fila2 += 1

    wb.save(ARCHIVO_SALIDA)
    return con_emails


# ============================================================
#  MAIN
# ============================================================

if __name__ == '__main__':
    print("=" * 60)
    print("  🕷️  B2B Email Scraper v2 — Búsqueda Precisa")
    print("=" * 60)
    print(f"  Query       : {QUERY}")
    print(f"  Sitios max  : {MAX_RESULTADOS}")
    print(f"  Profundidad : {PROFUNDIDAD}")
    print(f"  Salida      : {ARCHIVO_SALIDA}")
    print("=" * 60)

    urls = buscar_en_ddgs(QUERY, MAX_RESULTADOS)
    if not urls:
        print("❌ No se encontraron URLs válidas. Prueba otra query.")
        exit()

    resultados = []
    for i, url in enumerate(urls, 1):
        print(f"[{i}/{len(urls)}] {url[:70]}")
        try:
            data = procesar_sitio(url)
            resultados.append(data)
            estado = f"✅ {len(data['emails'])} emails" if data['emails'] else "⬜ Sin emails"
            print(f"       {estado} → {data['nombre'][:50]}")
        except Exception as e:
            print(f"       ❌ Error: {e}")
        time.sleep(PAUSA_SEGUNDOS)

    print(f"\n💾 Guardando: {ARCHIVO_SALIDA}")
    total_con = guardar_excel(resultados, QUERY)
    total_em  = sum(len(r['emails']) for r in resultados)

    print("\n" + "=" * 60)
    print("  ✅  TERMINADO")
    print("=" * 60)
    print(f"  Sitios procesados : {len(resultados)}")
    print(f"  Con emails        : {total_con}")
    print(f"  Total emails      : {total_em}")
    print(f"  Archivo           : {ARCHIVO_SALIDA}")
    print("=" * 60)
