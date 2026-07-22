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
DATASET_ID = "o1lfcIONLh1IpbFT8"  # Reuse the baseline dataset
MAX_THREADS = 20

# Relevance classifications
HIGH_KEYWORDS = ['concesionaria', 'concesionario', 'motos', 'moto', 'autos', 'auto', 'vehiculo', 'vehículos', 'taller', 'mecanico', 'mecánica', 'repuestos', 'autopartes', 'logistica', 'logística', 'transporte', 'fletes', 'mudanzas', 'envios', 'despacho', 'distribuidora', 'mayorista', 'comercializadora', 'fabrica', 'fábrica', 'industria', 'manufactura', 'citricola', 'citrícola', 'azucar', 'azúcar', 'ingenio', 'metalurgica', 'metalúrgica', 'quimica', 'química', 'cooperativa']
MEDIUM_KEYWORDS = ['estudio contable', 'auditoria', 'auditoría', 'consultora', 'asesor', 'clinica', 'clínica', 'sanatorio', 'hospital', 'laboratorio', 'medico', 'médica', 'hotel', 'alojamiento', 'turismo', 'inmobiliaria', 'propiedades', 'bienes raices', 'software', 'tecnologia', 'tecnología', 'sistemas', 'seguridad', 'vigilancia', 'servicios', 'empresa de servicios', 'marketing', 'publicidad']

def classify_business(title, categories):
    title_lower = title.lower()
    cats_lower = [c.lower() for c in categories] if categories else []
    
    # Check High Relevance
    for kw in HIGH_KEYWORDS:
        if kw in title_lower or any(kw in cat for cat in cats_lower):
            # Categorize specifically
            if any(x in kw for x in ['concesionaria', 'concesionario', 'motos', 'moto', 'autos', 'auto', 'vehiculo', 'vehículos']):
                return "Alta", "Automotriz / Concesionaria / Postventa"
            if any(x in kw for x in ['taller', 'mecanico', 'mecánica', 'repuestos', 'autopartes']):
                return "Alta", "Automotriz / Taller y Repuestos"
            if any(x in kw for x in ['logistica', 'logística', 'transporte', 'fletes', 'envios', 'despacho']):
                return "Alta", "Logística y Transporte"
            if any(x in kw for x in ['distribuidora', 'mayorista', 'comercializadora']):
                return "Alta", "Distribuidora / Comercialización"
            if any(x in kw for x in ['fabrica', 'fábrica', 'industria', 'manufactura', 'citricola', 'citrícola', 'azucar', 'azúcar', 'ingenio', 'metalurgica', 'metalúrgica', 'quimica', 'química']):
                return "Alta", "Fábrica / Industria"
            return "Alta", "Operaciones / Cooperativa"
            
    # Check Medium Relevance
    for kw in MEDIUM_KEYWORDS:
        if kw in title_lower or any(kw in cat for cat in cats_lower):
            if any(x in kw for x in ['estudio contable', 'auditoria', 'auditoría', 'consultora', 'asesor']):
                return "Media", "Administración / Auditoría / Consultoría"
            if any(x in kw for x in ['clinica', 'clínica', 'sanatorio', 'hospital', 'laboratorio', 'medico', 'médica']):
                return "Media", "Salud / Operaciones y Administración"
            if any(x in kw for x in ['hotel', 'alojamiento', 'turismo']):
                return "Media", "Hotelería y Servicios"
            if any(x in kw for x in ['inmobiliaria', 'propiedades', 'bienes raices']):
                return "Media", "Bienes Raíces / Inmobiliaria"
            if any(x in kw for x in ['software', 'tecnologia', 'tecnología', 'sistemas']):
                return "Media", "Tecnología / Sistemas"
            if any(x in kw for x in ['seguridad', 'vigilancia']):
                return "Media", "Servicios de Seguridad"
            return "Media", "Servicios Corporativos"
            
    return None, None

SOCIAL_DOMAINS = {
    "linkedin": r"(linkedin\.com/(company|in)/[a-zA-Z0-9_\-\.]+)",
    "instagram": r"(instagram\.com/[a-zA-Z0-9_\-\.]+)",
    "facebook": r"(facebook\.com/[a-zA-Z0-9_\-\.]+)",
    "twitter": r"((twitter\.com|x\.com)/[a-zA-Z0-9_\-\.]+)"
}

JOB_KEYWORDS = ["busqueda", "búsqueda", "vacante", "buscamos", "oferta", "puesto", "contratando", "postular", "postulate", "postulá", "selección", "seleccion", "unete", "únete", "cv", "empleo", "trabaja", "rrhh", "ingreso"]
PROFILE_KEYWORDS = ["administracion", "administración", "administrativo", "administrativa", "postventa", "post-venta", "recepcion", "recepción", "taller", "garantia", "garantía", "logistica", "logística", "operaciones", "operativo", "auditoria", "auditoría", "auditor", "control de gestion", "control de gestión", "procesos", "coordinador", "coordinadora", "atencion al cliente", "atención al cliente", "facturacion", "facturación", "caja", "cajero", "cajera", "stock", "deposito", "depósito", "despacho"]

def clean_url(url):
    if not url:
        return None
    url = url.strip()
    if not url.startswith(('http://', 'https://')):
        url = 'https://' + url
    return url

def is_social_url(url):
    if not url:
        return False
    url_lower = url.lower()
    return any(domain in url_lower for domain in ['facebook.com', 'instagram.com', 'linkedin.com', 'twitter.com', 'x.com', 'youtube.com'])

def find_active_jobs_in_text(text):
    clean_text = re.sub(r'\s+', ' ', text)
    sentences = re.split(r'[.!?•\n\r]', clean_text)
    
    found_sentences = []
    for s in sentences:
        s_clean = s.strip()
        if len(s_clean) < 12 or len(s_clean) > 180:
            continue
        s_lower = s_clean.lower()
        if any(kw in s_lower for kw in JOB_KEYWORDS):
            if any(p_kw in s_lower for p_kw in PROFILE_KEYWORDS):
                found_sentences.append(s_clean)
                
    return list(set(found_sentences))[:2]

def scrape_website_for_job_info(url):
    cleaned = clean_url(url)
    if not cleaned:
        return {"email": None, "career_page": None, "linkedin": None, "job_posting": None}
        
    if is_social_url(cleaned):
        linkedin_match = re.search(SOCIAL_DOMAINS["linkedin"], cleaned, re.IGNORECASE)
        return {
            "email": None,
            "career_page": None,
            "linkedin": linkedin_match.group(1) if linkedin_match else None,
            "job_posting": None
        }
        
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36'
    }
    
    info = {"email": None, "career_page": None, "linkedin": None, "job_posting": None}
    emails_found = set()
    career_pages = set()
    linkedin_pages = set()
    job_sentences = []
    
    email_regex = r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,7}\b'
    
    def scan_page_content(soup_obj, page_url):
        text = soup_obj.get_text()
        found_jobs = find_active_jobs_in_text(text)
        job_sentences.extend(found_jobs)
        
        # Scan for emails
        for match in re.finditer(email_regex, text):
            email = match.group(0).lower()
            if not any(email.endswith(ext) for ext in ['.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.pdf', '.css', '.js']):
                emails_found.add(email)
                
        # Scan anchors
        for a in soup_obj.find_all('a', href=True):
            href = a['href'].strip()
            link_text = a.get_text().strip().lower()
            
            if href.startswith('/'):
                href = urllib.parse.urljoin(page_url, href)
            elif href.startswith('mailto:'):
                email = href[7:].split('?')[0].lower().strip()
                if re.match(email_regex, email):
                    emails_found.add(email)
                continue
                
            # Scan for social networks
            for name, regex in SOCIAL_DOMAINS.items():
                m = re.search(regex, href, re.IGNORECASE)
                if m:
                    if name == "linkedin":
                        linkedin_pages.add(m.group(1))
                        
            # Scan for career pages
            if any(c in href.lower() or c in link_text for c in ['trabaja', 'empleo', 'carrera', 'rrhh', 'contacto', 'contact', 'unete', 'únete', 'cv']):
                if not is_social_url(href):
                    career_pages.add(href)
                    
    try:
        response = requests.get(cleaned, headers=headers, timeout=8, allow_redirects=True)
        if response.status_code == 200:
            soup = BeautifulSoup(response.text, 'html.parser')
            scan_page_content(soup, cleaned)
            
            # If we found a career page, visit it to scan too
            if career_pages:
                career_url = list(career_pages)[0]
                try:
                    c_resp = requests.get(career_url, headers=headers, timeout=6, allow_redirects=True)
                    if c_resp.status_code == 200:
                        c_soup = BeautifulSoup(c_resp.text, 'html.parser')
                        scan_page_content(c_soup, career_url)
                except Exception:
                    pass
    except Exception:
        pass
        
    info["email"] = ", ".join(list(emails_found)) if emails_found else None
    info["career_page"] = list(career_pages)[0] if career_pages else None
    info["linkedin"] = list(linkedin_pages)[0] if linkedin_pages else None
    info["job_posting"] = " | ".join(list(set(job_sentences))) if job_sentences else None
    
    return info

def process_single_company(item):
    title = item.get('title')
    address = item.get('address')
    phone = item.get('phone')
    website = item.get('website')
    categories = item.get('categories', [])
    
    relevance, rubro = classify_business(title, categories)
    if not relevance:
        return None
        
    result = {
        'name': title,
        'rubro': rubro,
        'relevance': relevance,
        'address': address.strip() if address else None,
        'phone': phone.strip() if phone else None,
        'website': clean_url(website),
        'email': None,
        'linkedin_or_careers': None,
        'active_job': None,
        'has_contact': False
    }
    
    if result['website']:
        try:
            web_info = scrape_website_for_job_info(result['website'])
            result['email'] = web_info['email']
            
            # Combine LinkedIn or careers link
            contacts_list = []
            if web_info['linkedin']:
                # Clean up linkedin URL
                url = web_info['linkedin']
                if not url.startswith(('http://', 'https://')):
                    url = 'https://' + url
                contacts_list.append(url)
            if web_info['career_page']:
                contacts_list.append(web_info['career_page'])
                
            result['linkedin_or_careers'] = ", ".join(contacts_list) if contacts_list else None
            result['active_job'] = web_info['job_posting']
        except Exception:
            pass
            
    # Mark as having direct contact if email, phone, or career/social page is present
    if result['email'] or result['linkedin_or_careers'] or result['phone']:
        result['has_contact'] = True
        
    return result

def main():
    print("--- INICIANDO PROCESAMIENTO DE EMPRESAS PARA OMAR DIAMBRA ---")
    print(f"Descargando items del dataset: {DATASET_ID}...")
    
    seen_places = set()
    raw_items = []
    
    for item in client.dataset(DATASET_ID).iterate_items():
        title = item.get('title')
        place_id = item.get('placeId')
        
        if not title or place_id in seen_places:
            continue
        seen_places.add(place_id)
        raw_items.append(item)
        
    print(f"Total de registros únicos en la base de datos: {len(raw_items)}")
    
    print(f"Filtrando y analizando sitios web en paralelo (hilos: {MAX_THREADS})...")
    processed_companies = []
    
    with ThreadPoolExecutor(max_workers=MAX_THREADS) as executor:
        futures = {executor.submit(process_single_company, item): item for item in raw_items}
        
        completed = 0
        for future in as_completed(futures):
            res = future.result()
            if res:
                processed_companies.append(res)
            completed += 1
            if completed % 50 == 0 or completed == len(raw_items):
                print(f"Progreso: {completed}/{len(raw_items)} empresas procesadas...")
                
    print(f"\nSe encontraron {len(processed_companies)} empresas coincidentes con los sectores objetivo.")
    
    # Priority Scoring for Omar
    # Score:
    # 4 points: Vacancy found (Yellow)
    # 3 points: High Relevance + Contact (Green)
    # 2 points: Medium Relevance + Contact (Blue)
    # 1 point: High Relevance without direct email/web contact (Grey)
    # 0 points: Medium Relevance without contact info
    for c in processed_companies:
        score = 0
        if c['active_job']:
            score = 4
        elif c['relevance'] == "Alta":
            if c['email'] or c['linkedin_or_careers']:
                score = 3
            else:
                score = 1
        elif c['relevance'] == "Media":
            if c['email'] or c['linkedin_or_careers']:
                score = 2
            else:
                score = 0
        c['score'] = score

    # Sort: higher score first, then high relevance, then name
    processed_companies.sort(key=lambda x: (-x['score'], 0 if x['relevance'] == "Alta" else 1, x['name'] if x['name'] else ""))
    
    # Limit to exactly 200 companies as requested by the user
    final_companies = processed_companies[:200]
    print(f"Seleccionando las {len(final_companies)} mejores empresas con mayor prioridad para el Excel.")
    
    # Generate styled Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Postulaciones Omar"
    ws.views.sheetView[0].showGridLines = True
    
    # Theme definition (Navy Corporate)
    navy_header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid") # Deep corporate navy blue
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    
    zebra_fill = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid") # Light grayish-blue zebra tint
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    # Priority status conditional fills
    green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid") # High relevance + contact
    blue_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")  # Medium relevance + contact
    yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid") # Active job found
    grey_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")   # High relevance, no direct email
    
    cell_font = Font(name="Calibri", size=10, color="000000")
    bold_cell_font = Font(name="Calibri", size=10, bold=True, color="000000")
    
    thin_border_side = Side(border_style="thin", color="D9D9D9")
    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    
    headers = [
        "Nombre de la empresa",
        "Rubro / Sector",
        "Relevancia",
        "Dirección",
        "Número de teléfono",
        "Sitio web",
        "Correo electrónico / RRHH",
        "LinkedIn / Carreras",
        "Observaciones / Vacantes"
    ]
    
    ws.append(headers)
    
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = navy_header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
        
    ws.row_dimensions[1].height = 28
    
    for idx, c in enumerate(final_companies):
        row_num = idx + 2
        ws.row_dimensions[row_num].height = 20
        
        # Color coding row selection based on score/priority
        if c['score'] == 4:
            row_fill = yellow_fill
            obs = f"VACANTE DETECTADA: {c['active_job']}"
        elif c['score'] == 3:
            row_fill = green_fill
            obs = "Prioridad Alta - Concesionaria, logística o industria con contacto directo verificado."
        elif c['score'] == 2:
            row_fill = blue_fill
            obs = "Prioridad Media - Administración/servicios corporativos con contacto verificado."
        elif c['score'] == 1:
            row_fill = grey_fill
            obs = "Prioridad Alta - Se sugiere postulación espontánea telefónica o presencial."
        else:
            row_fill = zebra_fill if idx % 2 == 1 else white_fill
            obs = "Prioridad Media - Sin datos de contacto directo en la web."
            
        row_data = [
            c['name'],
            c['rubro'],
            c['relevance'],
            c['address'] or "No especificada",
            c['phone'] or "No especificado",
            c['website'] or "No especificado",
            c['email'] or "No especificado",
            c['linkedin_or_careers'] or "No especificado",
            obs
        ]
        
        ws.append(row_data)
        
        for col_num in range(1, len(row_data) + 1):
            cell = ws.cell(row=row_num, column=col_num)
            cell.fill = row_fill
            cell.font = bold_cell_font if col_num == 1 else cell_font
            cell.border = cell_border
            cell.alignment = Alignment(horizontal="left", vertical="center")
            
    # Auto-fit columns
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
        
    ws.auto_filter.ref = f"A1:I{len(final_companies) + 1}"
    
    output_filename = "posible_trabajo_omar.xlsx"
    wb.save(output_filename)
    print(f"\n--- COMPLETADO: Planilla generada con {len(final_companies)} registros en '{output_filename}' ---")

if __name__ == '__main__':
    main()
