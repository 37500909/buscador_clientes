import os
import re
import sys
import urllib.parse
import requests
from bs4 import BeautifulSoup
import pandas as pd
from apify_client import ApifyClient
from concurrent.futures import ThreadPoolExecutor, as_completed
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Configuration
if os.path.exists(".env"):
    with open(".env", "r") as f:
        for line in f:
            if line.strip() and not line.startswith("#"):
                parts = line.strip().split("=", 1)
                if len(parts) == 2:
                    os.environ[parts[0].strip()] = parts[1].strip()

API_TOKEN = os.environ.get("APIFY_API_TOKEN")
if not API_TOKEN:
    print("Error: La variable de entorno APIFY_API_TOKEN no está configurada.")
    print("Por favor, configúrala o crea un archivo .env con: APIFY_API_TOKEN=tu_token")
    sys.exit(1)

client = ApifyClient(API_TOKEN)

CATEGORIES = [
    "agropecuaria",
    "agricola",
    "citricola",
    "ingenio azucarero",
    "maquinaria agricola",
    "semilleria",
    "agroquimicos",
    "acopio de granos",
    "cooperativa agricola",
    "vivero citrico",
    "agroservicios"
]

LOCATION = "Tucumán, Argentina"
MAX_PLACES_PER_SEARCH = 100
MAX_THREADS = 20

SOCIAL_DOMAINS = {
    "instagram": r"(instagram\.com/[a-zA-Z0-9_\-\.]+)",
    "facebook": r"(facebook\.com/[a-zA-Z0-9_\-\.]+)",
    "linkedin": r"(linkedin\.com/(company|in)/[a-zA-Z0-9_\-\.]+)",
    "twitter": r"((twitter\.com|x\.com)/[a-zA-Z0-9_\-\.]+)",
    "youtube": r"(youtube\.com/(c|channel|user|@[a-zA-Z0-9_\-\.]+))"
}

EMAIL_REGEX = r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b"

# Exclude image/asset extensions or placeholder emails
EXCLUDED_EMAIL_EXTENSIONS = ['.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js']
EXCLUDED_EMAIL_USERNAMES = ['bootstrap', 'jquery', 'sentry', 'example', 'email', 'domain']

def clean_url(url):
    if not url:
        return None
    url = url.strip()
    # Remove google maps redirect if present
    if "google.com/url?q=" in url:
        parsed = urllib.parse.urlparse(url)
        queries = urllib.parse.parse_qs(parsed.query)
        if "q" in queries:
            url = queries["q"][0]
    if not url.startswith(('http://', 'https://')):
        url = 'https://' + url
    return url

def is_social_url(url):
    if not url:
        return False
    url_lower = url.lower()
    return any(domain in url_lower for domain in ['facebook.com', 'instagram.com', 'linkedin.com', 'twitter.com', 'x.com', 'youtube.com'])

def get_html(url):
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36'
    }
    try:
        response = requests.get(url, headers=headers, timeout=8, allow_redirects=True)
        if response.status_code == 200:
            return response.text
    except Exception:
        pass
    return None

def extract_contacts_from_html(html, base_url):
    if not html:
        return set(), {}, None
        
    soup = BeautifulSoup(html, 'html.parser')
    text = soup.get_text()
    
    # Extract emails
    found_emails = set()
    for email in re.findall(EMAIL_REGEX, text):
        email_lower = email.lower()
        # Filter out common false positives
        if any(email_lower.endswith(ext) for ext in EXCLUDED_EMAIL_EXTENSIONS):
            continue
        username = email_lower.split('@')[0]
        if any(un in username for un in EXCLUDED_EMAIL_USERNAMES):
            continue
        found_emails.add(email)
        
    # Extract socials
    socials = {}
    contact_page_url = None
    
    for a in soup.find_all('a', href=True):
        href = a['href'].strip()
        if href.startswith('/'):
            href = urllib.parse.urljoin(base_url, href)
            
        # Social media detection
        for name, regex in SOCIAL_DOMAINS.items():
            match = re.search(regex, href, re.IGNORECASE)
            if match:
                if any(x in href.lower() for x in ['share', 'sharer.php', 'intent/tweet', 'whatsapp.com', 'mailto:']):
                    continue
                matched_url = match.group(1)
                if not matched_url.startswith(('http://', 'https://')):
                    matched_url = 'https://' + matched_url
                socials[name] = matched_url
                
        # Find contact page link if we need to search further
        href_lower = href.lower()
        if any(c in href_lower for c in ['contacto', 'contact', 'nosotros', 'about', 'escribinos', 'rrhh', 'empleo']):
            if not contact_page_url and not is_social_url(href):
                contact_page_url = href
                
    return found_emails, socials, contact_page_url

def process_website(url):
    cleaned = clean_url(url)
    if not cleaned:
        return None, None
        
    if is_social_url(cleaned):
        return None, cleaned
        
    html = get_html(cleaned)
    emails, socials, contact_url = extract_contacts_from_html(html, cleaned)
    
    # If no emails found on homepage, try contact page
    if not emails and contact_url:
        contact_html = get_html(contact_url)
        c_emails, c_socials, _ = extract_contacts_from_html(contact_html, contact_url)
        emails.update(c_emails)
        socials.update(c_socials)
        
    email_str = ", ".join(list(emails)) if emails else None
    
    # Select best social links
    priority_order = ['instagram', 'facebook', 'linkedin', 'twitter', 'youtube']
    ordered_links = []
    for p in priority_order:
        if p in socials:
            ordered_links.append(socials[p])
    for k, v in socials.items():
        if v not in ordered_links:
            ordered_links.append(v)
            
    socials_str = ", ".join(ordered_links) if ordered_links else None
    
    return email_str, socials_str

def process_single_lead(item):
    title = item.get('title')
    address = item.get('address')
    phone = item.get('phone')
    website = item.get('website')
    category = item.get('categoryName') or (item.get('categories')[0] if item.get('categories') else "Agro")
    
    if phone:
        phone = phone.strip()
    
    email = None
    socials = None
    
    if website:
        try:
            email, socials = process_website(website)
        except Exception:
            pass
            
    return {
        'name': title,
        'category': category,
        'address': address.strip() if address else None,
        'phone': phone,
        'website': clean_url(website),
        'email': email,
        'social_media': socials
    }

def main():
    print("--- INICIANDO BÚSQUEDA DE EMPRESAS DEL AGRO EN TUCUMÁN ---")
    
    run_input = {
        "searchStringsArray": CATEGORIES,
        "locationQuery": LOCATION,
        "maxCrawledPlacesPerSearch": MAX_PLACES_PER_SEARCH,
        "language": "es"
    }
    
    print(f"Ubicación de búsqueda: '{LOCATION}'")
    print(f"Categorías agrícolas a buscar: {', '.join(CATEGORIES)}")
    print("Iniciando actor de Apify (compass/crawler-google-places)...")
    
    try:
        run_info = client.actor("compass/crawler-google-places").call(run_input=run_input)
        dataset_id = run_info.default_dataset_id
        print(f"Búsqueda finalizada. ID del dataset: {dataset_id}")
    except Exception as e:
        print(f"Error al llamar al actor de Apify: {e}")
        sys.exit(1)
        
    print("Descargando y filtrando registros del dataset...")
    seen_places = set()
    raw_items = []
    
    # We want agricultural businesses. Let's do some verification.
    for item in client.dataset(dataset_id).iterate_items():
        title = item.get('title')
        place_id = item.get('placeId')
        phone = item.get('phone')
        address = item.get('address')
        
        if not title:
            continue
            
        if place_id in seen_places:
            continue
        seen_places.add(place_id)
        
        # We need a way to contact them (either phone, website or address is a must, but phone is best)
        if not phone and not item.get('website'):
            continue
            
        # Ensure it is in Tucumán (sanity check on address)
        if address and not any(loc in address.lower() for loc in ['tucuman', 'tucumán', 'yerba buena', 'lules', 'concepcion', 'concepción', 'monteros', 'famailla', 'famaillá', 'tafi', 'tafí']):
            continue
            
        raw_items.append(item)
        
    print(f"Se encontraron {len(raw_items)} empresas del agro únicas con datos básicos en Tucumán.")
    
    if not raw_items:
        print("Error: No se encontraron empresas. Prueba expandir los términos o verifica el token.")
        sys.exit(1)
        
    print(f"Procesando {len(raw_items)} sitios web en paralelo (hilos: {MAX_THREADS}) para extraer contactos...")
    processed_leads = []
    
    with ThreadPoolExecutor(max_workers=MAX_THREADS) as executor:
        futures = {executor.submit(process_single_lead, item): item for item in raw_items}
        
        completed = 0
        for future in as_completed(futures):
            res = future.result()
            if res:
                processed_leads.append(res)
            completed += 1
            if completed % 10 == 0 or completed == len(raw_items):
                print(f"Progreso: {completed}/{len(raw_items)} webs analizadas...")
                
    # Prioritization and Filtering for EXACTLY 100 leads
    # Priority score:
    # 3 points: Has Phone AND Email
    # 2 points: Has Phone AND Website
    # 1 point: Has Phone only
    # 0 points: Has Website/Socials but no phone (harder to call, but still contactable)
    def get_priority_score(lead):
        score = 0
        if lead['phone']:
            score += 2
            if lead['email']:
                score += 1
        elif lead['email'] or lead['website']:
            score += 1
        return score
        
    for lead in processed_leads:
        lead['score'] = get_priority_score(lead)
        
    # Sort: highest score first, then alphabetically by name
    processed_leads.sort(key=lambda x: (-x['score'], x['name'] if x['name'] else ""))
    
    # Select exactly 100 (or pad if less, but let's take up to 100)
    final_leads = processed_leads[:100]
    
    # If we have less than 100, warn but save what we have
    if len(final_leads) < 100:
        print(f"Advertencia: Solo se encontraron {len(final_leads)} prospectos calificados. Procederemos con estos.")
        
    print(f"Exportando {len(final_leads)} leads a Excel con estilos agroindustriales...")
    
    # Create Excel sheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Prospectos Agro Tucumán"
    
    # Enable grid lines
    ws.views.sheetView[0].showGridLines = True
    
    # Define Styles
    header_fill = PatternFill(start_color="1F4E37", end_color="1F4E37", fill_type="solid") # Dark forest green
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    
    zebra_fill = PatternFill(start_color="F4F8F3", end_color="F4F8F3", fill_type="solid") # Light greenish tint
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    cell_font = Font(name="Calibri", size=10, bold=False, color="000000")
    bold_cell_font = Font(name="Calibri", size=10, bold=True, color="000000")
    
    thin_border_side = Side(border_style="thin", color="D9D9D9")
    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    
    # Add Header Row
    headers = [
        "Nombre de la empresa",
        "Rubro / Actividad",
        "Dirección",
        "Número de teléfono",
        "Sitio web",
        "Correo electrónico",
        "Redes sociales"
    ]
    
    ws.append(headers)
    
    # Style Header Row
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
        
    ws.row_dimensions[1].height = 28
    
    # Add Data Rows
    for idx, lead in enumerate(final_leads):
        row_data = [
            lead['name'],
            lead['category'],
            lead['address'] or "No especificada",
            lead['phone'] or "No especificado",
            lead['website'] or "No especificado",
            lead['email'] or "No especificado",
            lead['social_media'] or "No especificada"
        ]
        ws.append(row_data)
        
        row_num = idx + 2
        ws.row_dimensions[row_num].height = 20
        row_fill = zebra_fill if idx % 2 == 1 else white_fill
        
        for col_num in range(1, len(row_data) + 1):
            cell = ws.cell(row=row_num, column=col_num)
            cell.fill = row_fill
            cell.font = bold_cell_font if col_num == 1 else cell_font
            cell.border = cell_border
            
            # Alignments
            if col_num in [4, 5, 6]:  # Phone, Website, Email
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                
    # Auto-fit Column Widths
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = str(cell.value or '')
            if len(val) > 40:
                max_len = max(max_len, 40)
            else:
                max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
        
    # Enable AutoFilter
    ws.auto_filter.ref = f"A1:G{len(final_leads) + 1}"
    
    # Save Workbook
    output_filename = "agro_leads_tucuman.xlsx"
    wb.save(output_filename)
    print(f"\n--- COMPLETADO: Planilla generada con {len(final_leads)} registros en '{output_filename}' ---")

if __name__ == '__main__':
    main()
