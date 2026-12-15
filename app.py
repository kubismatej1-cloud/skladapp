import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import requests
from bs4 import BeautifulSoup
from urllib.parse import urljoin
import re
import uuid
from datetime import datetime
import time

# --- NASTAVENÍ STRÁNKY ---
st.set_page_config(page_title="Sdílený sklad – Nový Dvůr", page_icon="📦", layout="wide")

# --- PŘIPOJENÍ KE GOOGLE SHEETS ---
@st.cache_resource
def get_gspread_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)

def get_spreadsheet():
    client = get_gspread_client()
    return client.open_by_key(st.secrets["spreadsheet_id"])

# --- KONTROLA A VYTVOŘENÍ LISTŮ ---
SCHEMA = {
    "Sklady": ["sklad_id", "nazev", "spravce"],
    "Katalog": ["produkt_id", "kod_produktu", "nazev", "varianta_gramaz", "kategorie", "cena", "min_limit", "obrazek_url", "url_zdroj"],
    "Zasoby": ["sklad_id", "produkt_id", "pocet"],
    "Zadosti_a_Historie": ["zaznam_id", "datum", "typ", "stav", "odkud_sklad_id", "kam_sklad_id", "produkt_id", "pocet", "poznamka"]
}

def init_sheets():
    sh = get_spreadsheet()
    existing_titles = [ws.title for ws in sh.worksheets()]
    for title, headers in SCHEMA.items():
        if title not in existing_titles:
            ws = sh.add_worksheet(title=title, rows=1000, cols=len(headers))
            ws.append_row(headers)

# --- NAČÍTÁNÍ DAT S CACHE ---
@st.cache_data(ttl=60)
def load_all_data():
    sh = get_spreadsheet()
    data = {}
    for title, headers in SCHEMA.items():
        try:
            ws = sh.worksheet(title)
            records = ws.get_all_records()
            df = pd.DataFrame(records)
            if df.empty:
                df = pd.DataFrame(columns=headers)
            else:
                for col in headers:
                    if col not in df.columns:
                        df[col] = ""
        except Exception:
            df = pd.DataFrame(columns=headers)
        data[title] = df
    return data

def clear_cache():
    st.cache_data.clear()

# --- POMOCNÉ FUNKCE PRO ZÁPIS ---
def append_row_to_sheet(sheet_name, row_values):
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    ws.append_row(row_values)

def update_stock(sklad_id, produkt_id, delta_pocet, set_exact=False):
    sh = get_spreadsheet()
    ws = sh.worksheet("Zasoby")
    records = ws.get_all_records()
    
    found_row_idx = None
    current_qty = 0
    for idx, r in enumerate(records, start=2):
        if str(r.get("sklad_id")) == str(sklad_id) and str(r.get("produkt_id")) == str(produkt_id):
            found_row_idx = idx
            try:
                current_qty = int(r.get("pocet", 0))
            except ValueError:
                current_qty = 0
            break

    new_qty = delta_pocet if set_exact else max(0, current_qty + delta_pocet)

    if found_row_idx:
        ws.update_cell(found_row_idx, 3, new_qty)
    else:
        ws.append_row([str(sklad_id), str(produkt_id), new_qty])

# --- CHYTRÝ SCRAPER PRO OBCHOD.NOVYDVUR.CZ (Z HLAVNÍ STRÁNKY / KATEGORIÍ) ---
def scrape_novydvur_eshop(start_url="https://obchod.novydvur.cz/"):
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept-Language": "cs-CZ,cs;q=0.9"
    })
    
    base_url = "https://obchod.novydvur.cz/"
    status_text = st.empty()
    progress_bar = st.progress(0)
    
    status_text.text("Načítám seznam kategorií z e-shopu...")
    resp = session.get(start_url, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    
    # Získání odkazů na kategorie z hlavního menu nebo použití zadané URL
    category_urls = set()
    if start_url.rstrip("/") != base_url.rstrip("/"):
        category_urls.add(start_url)
    else:
        known_cats = [
            "potraviny/", "horcice/", "sladke-pomazanky-a-kremy/", "speciality/",
            "cokolady/", "vceli-produkty/", "kava-a-cikorka/", "dzemy-a-rosoly/",
            "snidane/", "susenky/", "potravinove-doplnky-a-vitaminy/",
            "prirodni-kosmetika/", "knihy/", "darkove-balicky/"
        ]
        for c in known_cats:
            category_urls.add(urljoin(base_url, c))
        for a in soup.select("nav a, .menu-helper a, #navigation a"):
            href = a.get("href", "")
            if href.startswith("/") and len(href) > 2:
                full = urljoin(base_url, href)
                if not any(x in full for x in ["/kontakty", "/o-nas", "/aktuality", "/recepty", "/kosik", "/prihlaseni", "/registrace", "/obchodni-podminky", "/podminky-ochrany", "/certifikaty", "/b2b"]):
                    category_urls.add(full)

    # Projití kategorií (včetně stránkování) a sběr odkazů na konkrétní produkty
    product_urls = set()
    cat_list = sorted(list(category_urls))
    for idx, cat_url in enumerate(cat_list):
        status_text.text(f"Procházím kategorii ({idx+1}/{len(cat_list)}): {cat_url}")
        page_url = cat_url
        visited_pages = set()
        while page_url and page_url not in visited_pages:
            visited_pages.add(page_url)
            try:
                r = session.get(page_url, timeout=10)
                if r.status_code != 200:
                    break
                c_soup = BeautifulSoup(r.text, "html.parser")
                # Shoptet produktové karty
                for p_link in c_soup.select(".product .name, .p-in a.name, [data-testid='productCardName'], .products-block .p a.image"):
                    href = p_link.get("href")
                    if href:
                        product_urls.add(urljoin(base_url, href))
                # Další stránka v kategorii
                next_btn = c_soup.select_one("a.next.pagination-link, .pagination a.next, link[rel='next']")
                if next_btn and next_btn.get("href"):
                    page_url = urljoin(base_url, next_btn["href"])
                else:
                    page_url = None
            except Exception:
                break

    prod_list = sorted(list(product_urls))
    total = len(prod_list)
    if total == 0:
        status_text.empty()
        progress_bar.empty()
        return []

    extracted_items = []
    for i, url in enumerate(prod_list):
        status_text.text(f"Stahuji produkt {i+1} z {total}...")
        progress_bar.progress((i + 1) / total)
        try:
            r = session.get(url, timeout=10)
            if r.status_code != 200:
                continue
            p_soup = BeautifulSoup(r.text, "html.parser")

            title_el = p_soup.find("h1")
            nazev = title_el.get_text(strip=True) if title_el else "Neznámý produkt"

            # Cena
            cena = 0.0
            price_meta = p_soup.find("meta", {"property": "product:price:amount"}) or p_soup.find("meta", {"property": "og:price:amount"})
            price_el = p_soup.select_one(".price-final-holder") or p_soup.select_one("[data-testid='productCardPrice']")
            if price_meta and price_meta.get("content"):
                try:
                    cena = float(price_meta["content"].replace(",", "."))
                except ValueError:
                    pass
            elif price_el:
                raw_price = re.sub(r"[^\d,\.]", "", price_el.get_text())
                if raw_price:
                    try:
                        cena = float(raw_price.replace(",", "."))
                    except ValueError:
                        pass

            # Kód produktu
            code_el = p_soup.select_one("[data-testid='productCode']") or p_soup.select_one(".p-code span")
            kod_produktu = code_el.get_text(strip=True) if code_el else ""

            # Obrázek
            img_meta = p_soup.find("meta", {"property": "og:image"})
            obrazek_url = img_meta["content"] if img_meta and img_meta.get("content") else ""

            # Kategorie
            breadcrumbs = [a.get_text(strip=True) for a in p_soup.select(".breadcrumbs a, .breadcrumb a") if a.get_text(strip=True)]
            kategorie = breadcrumbs[-1] if len(breadcrumbs) > 1 else (breadcrumbs[0] if breadcrumbs else "Ostatní")

            # Varianty / gramáže
            variants = []
            select_options = p_soup.select("select.variant-select option, select[name*='parameter'] option")
            for opt in select_options:
                opt_text = opt.get_text(strip=True)
                if opt_text and "vyberte" not in opt_text.lower() and "zvolte" not in opt_text.lower():
                    variants.append(opt_text)

            if variants:
                for v in variants:
                    extracted_items.append({
                        "kod_produktu": kod_produktu,
                        "nazev": nazev,
                        "varianta_gramaz": v,
                        "kategorie": kategorie,
                        "cena": cena,
                        "obrazek_url": obrazek_url,
                        "url_zdroj": url
                    })
            else:
                gramaz_match = re.search(r"(\d+(?:[,\.]\d+)?\s*(?:g|kg|ml|l|ks))\b", nazev, re.IGNORECASE)
                varianta_gramaz = gramaz_match.group(1) if gramaz_match else "Standard"
                extracted_items.append({
                    "kod_produktu": kod_produktu,
                    "nazev": nazev,
                    "varianta_gramaz": varianta_gramaz,
                    "kategorie": kategorie,
                    "cena": cena,
                    "obrazek_url": obrazek_url,
                    "url_zdroj": url
                })
            time.sleep(0.05)
        except Exception:
            continue

    status_text.empty()
    progress_bar.empty()
    return extracted_items

# --- PŘIHLÁŠENÍ ---
if "role" not in st.session_state:
    st.session_state["role"] = None

if st.session_state["role"] is None:
    st.title("📦 Sdílený sklad – Opatství Nový Dvůr")
    st.write("Pro vstup do systému zadejte přístupové heslo.")
    pwd = st.text_input("Heslo", type="password")
    if st.button("Přihlásit se", type="primary"):
        if pwd == st.secrets.get("admin_password"):
            st.session_state["role"] = "admin"
            init_sheets()
            st.rerun()
        elif pwd == st.secrets.get("user_password"):
            st.session_state["role"] = "user"
            init_sheets()
            st.rerun()
        else:
            st.error("Nesprávné heslo. Zkuste to znovu.")
    st.stop()

# --- HLAVIČKA PO PŘIHLÁŠENÍ ---
role = st.session_state["role"]
col_h1, col_h2 = st.columns([4, 1])
with col_h1:
    role_badge = "🔑 Administrátor" if role == "admin" else "👤 Běžný uživatel (pouze čtení a žádosti)"
    st.title("📦 Sdílený sklad – Nový Dvůr")
    st.caption(f"Přihlášen jako: **{role_badge}**")
with col_h2:
    st.write("")
    if st.button("Odhlásit se"):
        st.session_state["role"] = None
        st.rerun()

data = load_all_data()
df_sklady = data["Sklady"]
df_katalog = data["Katalog"]
df_zasoby = data["Zasoby"]
df_historie = data["Zadosti_a_Historie"]

if role == "admin" and not df_historie.empty:
    ceka_count = len(df_historie[df_historie["stav"] == "CEKA"])
    if ceka_count > 0:
        st.warning(f"🔔 Máte **{ceka_count}** nevyřízených žádostí o přesun zboží! Vyřídíte je v záložce **Žádosti a historie**.")

if role == "admin":
    tabs = st.tabs([
        "🔍 Přehled skladu a katalog",
        "📥 Naskladnit zboží",
        "🔄 Žádosti a historie",
        "⚙️ Správa skladů a Import z webu"
    ])
else:
    tabs = st.tabs([
        "🔍 Přehled dostupnosti",
        "✉️ Požádat o přesun zboží",
        "📜 Moje odeslané žádosti"
    ])

# ==============================================================================
# ZÁLOŽKA 1: PŘEHLED SKLADU A KATALOGU
# ==============================================================================
with tabs[0]:
    st.subheader("Vyhledávání a dostupnost produktů")
    
    if df_katalog.empty:
        st.info("Katalog je zatím prázdný. Administrátor musí nejprve naimportovat produkty z webu.")
    else:
        f_col1, f_col2, f_col3 = st.columns([2, 1, 1])
        with f_col1:
            search_q = st.text_input("🔎 Hledat produkt (název, kód, gramáž)...", placeholder="Např. hořčice, 200 g, HOR90083")
        with f_col2:
            kategorie_list = ["Všechny kategorie"] + sorted(df_katalog["kategorie"].dropna().unique().tolist())
            sel_kat = st.selectbox("Kategorie", kategorie_list)
        with f_col3:
            sklad_options = {"ALL": "Všechny sklady dohromady"}
            if not df_sklady.empty:
                for _, r in df_sklady.iterrows():
                    sklad_options[str(r["sklad_id"])] = r["nazev"]
            sel_sklad = st.selectbox("Zobrazit stav pro sklad", list(sklad_options.keys()), format_func=lambda x: sklad_options[x])

        filtered = df_katalog.copy()
        if search_q:
            q_low = search_q.lower()
            filtered = filtered[
                filtered["nazev"].astype(str).str.lower().str.contains(q_low) |
                filtered["kod_produktu"].astype(str).str.lower().str.contains(q_low) |
                filtered["varianta_gramaz"].astype(str).str.lower().str.contains(q_low)
            ]
        if sel_kat != "Všechny kategorie":
            filtered = filtered[filtered["kategorie"] == sel_kat]

        celkova_hodnota_skladu = 0.0
        st.write(f"Nalezeno položek: **{len(filtered)}**")
        st.divider()

        for _, prod in filtered.iterrows():
            pid = str(prod["produkt_id"])
            cena_ks = float(prod["cena"]) if str(prod["cena"]).replace(".", "", 1).isdigit() else 0.0
            min_lim = int(prod["min_limit"]) if str(prod["min_limit"]).isdigit() else 0

            prod_zasoby = df_zasoby[df_zasoby["produkt_id"].astype(str) == pid]
            if sel_sklad == "ALL":
                pocet = int(pd.to_numeric(prod_zasoby["pocet"], errors="coerce").fillna(0).sum())
                rozpis_skladu = []
                for _, z in prod_zasoby.iterrows():
                    if int(z["pocet"]) > 0:
                        s_name = sklad_options.get(str(z["sklad_id"]), str(z["sklad_id"]))
                        rozpis_skladu.append(f"{s_name}: **{z['pocet']} ks**")
                detail_text = " | ".join(rozpis_skladu) if rozpis_skladu else "Není skladem na žádném skladu"
            else:
                z_row = prod_zasoby[prod_zasoby["sklad_id"].astype(str) == sel_sklad]
                pocet = int(pd.to_numeric(z_row["pocet"], errors="coerce").fillna(0).sum())
                detail_text = f"Sklad: **{sklad_options[sel_sklad]}**"

            hodnota_polozky = pocet * cena_ks
            celkova_hodnota_skladu += hodnota_polozky

            c_img, c_info, c_qty, c_price = st.columns([1, 3, 2, 2])
            with c_img:
                if prod["obrazek_url"]:
                    st.image(prod["obrazek_url"], width=80)
                else:
                    st.write("📦")
            with c_info:
                st.markdown(f"**{prod['nazev']}** ({prod['varianta_gramaz']})")
                st.caption(f"Kód: `{prod['kod_produktu']}` | Kategorie: {prod['kategorie']}")
                st.caption(detail_text)
            with c_qty:
                if pocet <= min_lim and min_lim > 0:
                    st.error(f"⚠️ Skladem: **{pocet} ks** (Limit: {min_lim})")
                elif pocet > 0:
                    st.success(f"✅ Skladem: **{pocet} ks**")
                else:
                    st.warning("⭕ Skladem: **0 ks**")
            with c_price:
                st.write(f"Cena/ks: **{cena_ks:,.0f} Kč**".replace(",", " "))
                st.write(f"Hodnota: **{hodnota_polozky:,.0f} Kč**".replace(",", " "))
            st.divider()

        st.metric("💰 Celková finanční hodnota zobrazených zásob", f"{celkova_hodnota_skladu:,.0f} Kč".replace(",", " "))

# ==============================================================================
# PRO ADMINISTRÁTORA
# ==============================================================================
if role == "admin":
    with tabs[1]:
        st.subheader("📥 Rychlé naskladnění a úprava množství")
        if df_sklady.empty or df_katalog.empty:
            st.warning("Nejprve založte alespoň jeden sklad a naimportujte katalog produktů v záložce Nastavení.")
        else:
            sklad_map = {str(r["sklad_id"]): r["nazev"] for _, r in df_sklady.iterrows()}
            target_sklad = st.selectbox("1. Vyberte cílový sklad:", list(sklad_map.keys()), format_func=lambda x: sklad_map[x], key="nasklad_sklad")
            
            search_nasklad = st.text_input("2. Vyhledejte produkt k naskladnění:", placeholder="Zadejte název nebo gramáž...", key="nasklad_search")
            
            kat_nasklad = df_katalog.copy()
            if search_nasklad:
                ql = search_nasklad.lower()
                kat_nasklad = kat_nasklad[
                    kat_nasklad["nazev"].astype(str).str.lower().str.contains(ql) |
                    kat_nasklad["varianta_gramaz"].astype(str).str.lower().str.contains(ql) |
                    kat_nasklad["kod_produktu"].astype(str).str.lower().str.contains(ql)
                ]

            st.write("3. Zadejte počet kusů k přidání a uložte:")
            for _, prod in kat_nasklad.head(30).iterrows():
                pid = str(prod["produkt_id"])
                cena_ks = float(prod["cena"]) if str(prod["cena"]).replace(".", "", 1).isdigit() else 0.0
                
                cur_z = df_zasoby[(df_zasoby["sklad_id"].astype(str) == target_sklad) & (df_zasoby["produkt_id"].astype(str) == pid)]
                cur_pocet = int(cur_z["pocet"].iloc[0]) if not cur_z.empty else 0

                col1, col2, col3, col4 = st.columns([1, 3, 2, 2])
                with col1:
                    if prod["obrazek_url"]:
                        st.image(prod["obrazek_url"], width=60)
                with col2:
                    st.markdown(f"**{prod['nazev']}** ({prod['varianta_gramaz']})")
                    st.caption(f"Cena: {cena_ks:,.0f} Kč | Aktuálně na skladu: **{cur_pocet} ks**")
                with col3:
                    add_qty = st.number_input("Počet ks", min_value=0, value=0, step=1, key=f"qty_{pid}", label_visibility="collapsed")
                with col4:
                    if st.button("➕ Přidat na sklad", key=f"btn_add_{pid}"):
                        if add_qty > 0:
                            update_stock(target_sklad, pid, add_qty, set_exact=False)
                            append_row_to_sheet("Zadosti_a_Historie", [
                                str(uuid.uuid4())[:8],
                                datetime.now().strftime("%Y-%m-%d %H:%M"),
                                "PRIJEM",
                                "SCHVALENO",
                                "",
                                target_sklad,
                                pid,
                                add_qty,
                                f"Naskladnění +{add_qty} ks"
                            ])
                            clear_cache()
                            st.success(f"Přidáno {add_qty} ks ({prod['nazev']})!")
                            st.rerun()
                st.divider()

    with tabs[2]:
        st.subheader("🔄 Žádosti o přesun ke schválení")
        sklad_map = {str(r["sklad_id"]): r["nazev"] for _, r in df_sklady.iterrows()}
        prod_map = {str(r["produkt_id"]): f"{r['nazev']} ({r['varianta_gramaz']})" for _, r in df_katalog.iterrows()}

        if df_historie.empty:
            st.info("Zatím nebyly vytvořeny žádné žádosti ani pohyby.")
        else:
            ceka_df = df_historie[df_historie["stav"] == "CEKA"]
            if ceka_df.empty:
                st.success("✅ Žádné nevyřízené žádosti nečekají.")
            else:
                for idx, row in ceka_df.iterrows():
                    zid = str(row["zaznam_id"])
                    odkud = sklad_map.get(str(row["odkud_sklad_id"]), str(row["odkud_sklad_id"]))
                    kam = sklad_map.get(str(row["kam_sklad_id"]), str(row["kam_sklad_id"]))
                    p_name = prod_map.get(str(row["produkt_id"]), str(row["produkt_id"]))
                    pocet = int(row["pocet"])

                    with st.container(border=True):
                        c1, c2, c3 = st.columns([3, 1, 1])
                        with c1:
                            st.markdown(f"**{p_name}** — **{pocet} ks**")
                            st.write(f"Odkud: **{odkud}** ➡️ Kam: **{kam}**")
                            if row["poznamka"]:
                                st.caption(f"Poznámka: {row['poznamka']}")
                        with c2:
                            if st.button("✅ Schválit přesun", key=f"app_{zid}", type="primary"):
                                update_stock(row["odkud_sklad_id"], row["produkt_id"], -pocet, set_exact=False)
                                update_stock(row["kam_sklad_id"], row["produkt_id"], pocet, set_exact=False)
                                sh = get_spreadsheet()
                                ws_h = sh.worksheet("Zadosti_a_Historie")
                                cell = ws_h.find(zid)
                                if cell:
                                    ws_h.update_cell(cell.row, 4, "SCHVALENO")
                                clear_cache()
                                st.success("Přesun schválen a stavy upraveny!")
                                st.rerun()
                        with c3:
                            if st.button("❌ Zamítnout", key=f"rej_{zid}"):
                                sh = get_spreadsheet()
                                ws_h = sh.worksheet("Zadosti_a_Historie")
                                cell = ws_h.find(zid)
                                if cell:
                                    ws_h.update_cell(cell.row, 4, "ZAMITNUTO")
                                clear_cache()
                                st.warning("Žádost zamítnuta.")
                                st.rerun()

            st.subheader("📜 Historie všech pohybů")
            st.dataframe(df_historie.iloc[::-1], use_container_width=True)

    with tabs[3]:
        col_s1, col_s2 = st.columns(2)
        
        with col_s1:
            st.subheader("🏢 Založit nový sklad")
            with st.form("form_new_sklad"):
                s_nazev = st.text_input("Název skladu (např. Hlavní sklad, Prodejna)")
                s_spravce = st.text_input("Jméno správce")
                if st.form_submit_button("Vytvořit sklad", type="primary"):
                    if s_nazev:
                        new_sid = f"SKL-{str(uuid.uuid4())[:6].upper()}"
                        append_row_to_sheet("Sklady", [new_sid, s_nazev, s_spravce])
                        clear_cache()
                        st.success(f"Sklad '{s_nazev}' byl založen!")
                        st.rerun()
                    else:
                        st.error("Zadejte název skladu.")

            if not df_sklady.empty:
                st.write("**Existující sklady:**")
                st.dataframe(df_sklady, use_container_width=True)

        with col_s2:
            st.subheader("🌐 Hromadný import z e-shopu Nový Dvůr")
            st.write("Stáhne všechny produkty včetně gramáží, cen a fotek přímo z kategorií e-shopu.")
            shop_input = st.text_input("URL e-shopu nebo konkrétní kategorie", value="https://obchod.novydvur.cz/")
            if st.button("🚀 Spustit hromadný import produktů", type="primary"):
                with st.spinner("Procházím kategorie a stahuji produkty (1–2 minuty)..."):
                    items = scrape_novydvur_eshop(shop_input)
                    if items:
                        sh = get_spreadsheet()
                        ws_kat = sh.worksheet("Katalog")
                        existing_records = ws_kat.get_all_records()
                        existing_keys = {(str(r.get("nazev")), str(r.get("varianta_gramaz"))) for r in existing_records}

                        rows_to_add = []
                        for item in items:
                            key = (item["nazev"], item["varianta_gramaz"])
                            if key not in existing_keys:
                                pid = f"PRD-{str(uuid.uuid4())[:6].upper()}"
                                rows_to_add.append([
                                    pid,
                                    item["kod_produktu"],
                                    item["nazev"],
                                    item["varianta_gramaz"],
                                    item["kategorie"],
                                    item["cena"],
                                    5,
                                    item["obrazek_url"],
                                    item["url_zdroj"]
                                ])
                                existing_keys.add(key)

                        if rows_to_add:
                            ws_kat.append_rows(rows_to_add)
                        clear_cache()
                        st.success(f"Hotovo! Naimportováno **{len(rows_to_add)}** nových položek/variant.")
                        st.rerun()
                    else:
                        st.error("Nepodařilo se načíst žádné produkty. Zkontrolujte zadanou URL.")

# ==============================================================================
# PRO BĚŽNÉHO UŽIVATELE
# ==============================================================================
if role == "user":
    with tabs[1]:
        st.subheader("✉️ Vytvořit žádost o přesun zboží")
        if len(df_sklady) < 2 or df_katalog.empty:
            st.info("Pro přesun zboží musí být v systému založeny alespoň 2 sklady a produkty v katalogu.")
        else:
            sklad_map = {str(r["sklad_id"]): r["nazev"] for _, r in df_sklady.iterrows()}
            prod_map = {str(r["produkt_id"]): f"{r['nazev']} ({r['varianta_gramaz']}) - {r['kod_produktu']}" for _, r in df_katalog.iterrows()}

            with st.form("user_request_form"):
                c1, c2 = st.columns(2)
                with c1:
                    odkud_id = st.selectbox("Odkud zboží vzít:", list(sklad_map.keys()), format_func=lambda x: sklad_map[x])
                with c2:
                    kam_id = st.selectbox("Kam zboží přesunout:", list(sklad_map.keys()), format_func=lambda x: sklad_map[x])

                vybrany_pid = st.selectbox("Vyberte produkt:", list(prod_map.keys()), format_func=lambda x: prod_map[x])
                pozadovany_pocet = st.number_input("Počet kusů k přesunu:", min_value=1, value=1, step=1)
                poznamka = st.text_input("Poznámka pro správce (volitelné):", placeholder="Např. Doplnění na prodejnu")

                if st.form_submit_button("Odeslat žádost o přesun", type="primary"):
                    if odkud_id == kam_id:
                        st.error("Zdrojový a cílový sklad nesmí být stejný.")
                    else:
                        append_row_to_sheet("Zadosti_a_Historie", [
                            str(uuid.uuid4())[:8],
                            datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "ZADOST",
                            "CEKA",
                            odkud_id,
                            kam_id,
                            vybrany_pid,
                            pozadovany_pocet,
                            poznamka
                        ])
                        clear_cache()
                        st.success("✅ Žádost byla odeslána administrátorovi ke schválení!")
                        st.rerun()

    with tabs[2]:
        st.subheader("📜 Stav odeslaných žádostí")
        if df_historie.empty:
            st.info("Zatím nebyly odeslány žádné žádosti.")
        else:
            zadosti_df = df_historie[df_historie["typ"] == "ZADOST"].iloc[::-1]
            st.dataframe(zadosti_df[["datum", "stav", "odkud_sklad_id", "kam_sklad_id", "produkt_id", "pocet", "poznamka"]], use_container_width=True)
