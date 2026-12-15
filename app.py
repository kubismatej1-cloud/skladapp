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
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

# --- NASTAVENÍ STRÁNKY ---
st.set_page_config(page_title="Sklad – Nový Dvůr", page_icon="📦", layout="wide")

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

# --- ODESÍLÁNÍ E-MAILU ---
def send_email_to_recipient(recipient_email, subject, body_text):
    sender = st.secrets.get("email_sender", "")
    app_password = st.secrets.get("email_app_password", "")
    if not sender or not app_password or not recipient_email:
        return False
    try:
        msg = MIMEMultipart()
        msg["From"] = f"Sklad Nový Dvůr <{sender}>"
        msg["To"] = recipient_email
        msg["Subject"] = subject
        msg.attach(MIMEText(body_text, "plain", "utf-8"))
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10) as server:
            server.login(sender, app_password)
            server.send_message(msg)
        return True
    except Exception:
        return False

# --- SCHÉMA TABULKY ---
SCHEMA = {
    "Sklady": ["sklad_id", "nazev", "spravce", "email_spravce", "heslo"],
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
        elif title == "Sklady":
            ws = sh.worksheet("Sklady")
            row1 = ws.row_values(1)
            if "email_spravce" not in row1:
                ws.update_cell(1, 4, "email_spravce")
            if "heslo" not in row1:
                ws.update_cell(1, 5, "heslo")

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

def append_row_to_sheet(sheet_name, row_values):
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    ws.append_row(row_values)

def append_rows_to_sheet(sheet_name, rows_list):
    sh = get_spreadsheet()
    ws = sh.worksheet(sheet_name)
    ws.append_rows(rows_list)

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

# --- SCRAPER PRO E-SHOP ---
def scrape_novydvur_eshop(start_url="https://obchod.novydvur.cz/"):
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept-Language": "cs-CZ,cs;q=0.9"
    })
    base_url = "https://obchod.novydvur.cz/"
    status_text = st.empty()
    progress_bar = st.progress(0)
    
    status_text.text("Načítám kategorie z e-shopu...")
    resp = session.get(start_url, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    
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

    product_urls = set()
    cat_list = sorted(list(category_urls))
    for idx, cat_url in enumerate(cat_list):
        status_text.text(f"Procházím kategorii ({idx+1}/{len(cat_list)})...")
        page_url = cat_url
        visited_pages = set()
        while page_url and page_url not in visited_pages:
            visited_pages.add(page_url)
            try:
                r = session.get(page_url, timeout=10)
                if r.status_code != 200:
                    break
                c_soup = BeautifulSoup(r.text, "html.parser")
                for p_link in c_soup.select(".product .name, .p-in a.name, [data-testid='productCardName'], .products-block .p a.image"):
                    href = p_link.get("href")
                    if href:
                        product_urls.add(urljoin(base_url, href))
                next_btn = c_soup.select_one("a.next.pagination-link, .pagination a.next, link[rel='next']")
                page_url = urljoin(base_url, next_btn["href"]) if (next_btn and next_btn.get("href")) else None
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

            code_el = p_soup.select_one("[data-testid='productCode']") or p_soup.select_one(".p-code span")
            kod_produktu = code_el.get_text(strip=True) if code_el else ""
            img_meta = p_soup.find("meta", {"property": "og:image"})
            obrazek_url = img_meta["content"] if img_meta and img_meta.get("content") else ""
            breadcrumbs = [a.get_text(strip=True) for a in p_soup.select(".breadcrumbs a, .breadcrumb a") if a.get_text(strip=True)]
            kategorie = breadcrumbs[-1] if len(breadcrumbs) > 1 else (breadcrumbs[0] if breadcrumbs else "Ostatní")

            variants = []
            for opt in p_soup.select("select.variant-select option, select[name*='parameter'] option"):
                opt_text = opt.get_text(strip=True)
                if opt_text and "vyberte" not in opt_text.lower() and "zvolte" not in opt_text.lower():
                    variants.append(opt_text)

            if variants:
                for v in variants:
                    extracted_items.append({
                        "kod_produktu": kod_produktu, "nazev": nazev, "varianta_gramaz": v,
                        "kategorie": kategorie, "cena": cena, "obrazek_url": obrazek_url, "url_zdroj": url
                    })
            else:
                gramaz_match = re.search(r"(\d+(?:[,\.]\d+)?\s*(?:g|kg|ml|l|ks))\b", nazev, re.IGNORECASE)
                varianta_gramaz = gramaz_match.group(1) if gramaz_match else "Standard"
                extracted_items.append({
                    "kod_produktu": kod_produktu, "nazev": nazev, "varianta_gramaz": varianta_gramaz,
                    "kategorie": kategorie, "cena": cena, "obrazek_url": obrazek_url, "url_zdroj": url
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
if "my_sklad_id" not in st.session_state:
    st.session_state["my_sklad_id"] = None
if "cart" not in st.session_state:
    st.session_state["cart"] = []

data = load_all_data()
df_sklady = data["Sklady"]
df_katalog = data["Katalog"]
df_zasoby = data["Zasoby"]
df_historie = data["Zadosti_a_Historie"]

if st.session_state["role"] is None:
    st.title("📦 Sdílený sklad – Nový Dvůr")
    st.write("Zadejte své osobní přístupové heslo.")
    pwd = st.text_input("Heslo", type="password")
    if st.button("Přihlásit se", type="primary"):
        init_sheets()
        if pwd == st.secrets.get("admin_password"):
            st.session_state["role"] = "admin"
            st.session_state["my_sklad_id"] = None
            st.rerun()
        else:
            matched_sklad = None
            for _, r in df_sklady.iterrows():
                row_pwd = str(r.get("heslo", "")).strip()
                if row_pwd and pwd == row_pwd:
                    matched_sklad = str(r["sklad_id"])
                    break
            if matched_sklad:
                st.session_state["role"] = "manager"
                st.session_state["my_sklad_id"] = matched_sklad
                st.rerun()
            else:
                st.error("Nesprávné heslo.")
    st.stop()

# --- HLAVIČKA PO PŘIHLÁŠENÍ ---
role = st.session_state["role"]
my_sklad_id = st.session_state["my_sklad_id"]

sklad_id_to_name = {}
sklad_id_to_email = {}
sklad_id_to_spravce = {}
for _, r in df_sklady.iterrows():
    sid = str(r["sklad_id"])
    spravce = str(r.get("spravce", "")).strip()
    sklad_id_to_name[sid] = f"{r['nazev']} ({spravce})" if spravce else r["nazev"]
    sklad_id_to_email[sid] = str(r.get("email_spravce", "")).strip()
    sklad_id_to_spravce[sid] = spravce or r["nazev"]

prod_id_to_name = {str(r["produkt_id"]): f"{r['nazev']} ({r['varianta_gramaz']})" for _, r in df_katalog.iterrows()}

col_h1, col_h2 = st.columns([4, 1])
with col_h1:
    if role == "admin":
        st.title("📦 Sdílený sklad – Nový Dvůr")
        st.caption("🔑 Přihlášen jako: **Hlavní administrátor (správa všech skladů)**")
    else:
        my_name = sklad_id_to_name.get(my_sklad_id, "Můj sklad")
        st.title(f"📦 {my_name}")
        st.caption("👤 Přihlášen jako správce tohoto skladu")
with col_h2:
    st.write("")
    if st.button("Odhlásit se"):
        st.session_state["role"] = None
        st.session_state["my_sklad_id"] = None
        st.session_state["cart"] = []
        st.rerun()

# --- VYSKAKOVACÍ DETAIL PRODUKTU (MODÁLNÍ OKNO PO KLIKNUTÍ NA KARTU) ---
@st.dialog("Detail produktu")
def show_product_modal(pid, target_sklad_for_edit):
    prod_rows = df_katalog[df_katalog["produkt_id"].astype(str) == str(pid)]
    if prod_rows.empty:
        st.error("Produkt nebyl nalezen.")
        return
    prod = prod_rows.iloc[0]
    nazev = str(prod["nazev"])
    gramaz = str(prod["varianta_gramaz"])
    kat = str(prod["kategorie"])
    kod = str(prod["kod_produktu"])
    url_zdroj = str(prod.get("url_zdroj", "")).strip()
    img_url = str(prod.get("obrazek_url", "")).strip()
    cena_ks = float(prod["cena"]) if str(prod["cena"]).replace(".", "", 1).isdigit() else 0.0

    c1, c2 = st.columns([1.2, 2])
    with c1:
        if img_url:
            st.image(img_url, use_container_width=True)
        else:
            st.markdown("### 📦")
    with c2:
        st.markdown(f"### {nazev}")
        st.write(f"**Gramáž / varianta:** {gramaz}")
        st.write(f"**Kategorie:** {kat}")
        if kod:
            st.write(f"**Kód produktu:** `{kod}`")
        st.write(f"**Cena:** {cena_ks:,.0f} Kč".replace(",", " "))
        if url_zdroj:
            st.link_button("🌐 Otevřít na e-shopu Nový Dvůr", url_zdroj)

    st.divider()
    st.markdown("#### 📊 Dostupnost na skladech:")
    p_zasoby = df_zasoby[df_zasoby["produkt_id"].astype(str) == str(pid)]
    my_cur_qty = 0
    for sid, sname in sklad_id_to_name.items():
        s_row = p_zasoby[p_zasoby["sklad_id"].astype(str) == sid]
        cnt = int(pd.to_numeric(s_row["pocet"], errors="coerce").fillna(0).sum())
        if sid == target_sklad_for_edit:
            my_cur_qty = cnt
        if cnt > 0:
            st.write(f"✅ **{sname}:** {cnt} ks")
        else:
            st.write(f"⭕ {sname}: 0 ks")

    # Ovládání mého skladu přímo z detailu produktu
    if target_sklad_for_edit:
        st.divider()
        st.markdown(f"#### ✏️ Upravit stav na skladu: {sklad_id_to_name.get(target_sklad_for_edit, '')}")
        st.caption(f"Aktuálně máte na skladě: **{my_cur_qty} ks**")
        qty_m = st.number_input("Počet kusů:", min_value=1, value=1, step=1, key=f"modal_qty_{pid}")
        b_col1, b_col2 = st.columns(2)
        with b_col1:
            if st.button("➕ Naskladnit (přidat)", type="primary", use_container_width=True, key=f"m_add_{pid}"):
                update_stock(target_sklad_for_edit, pid, qty_m, set_exact=False)
                append_row_to_sheet("Zadosti_a_Historie", [
                    str(uuid.uuid4())[:8], datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "PRIJEM", "SCHVALENO", "", target_sklad_for_edit, pid, qty_m,
                    f"Přidáno +{qty_m} ks ({sklad_id_to_name[target_sklad_for_edit]})"
                ])
                clear_cache()
                st.rerun()
        with b_col2:
            if my_cur_qty > 0:
                if st.button("➖ Odebrat (prodáno)", use_container_width=True, key=f"m_sub_{pid}"):
                    odebrat = min(my_cur_qty, qty_m)
                    update_stock(target_sklad_for_edit, pid, -odebrat, set_exact=False)
                    append_row_to_sheet("Zadosti_a_Historie", [
                        str(uuid.uuid4())[:8], datetime.now().strftime("%Y-%m-%d %H:%M"),
                        "VYDEJ", "SCHVALENO", target_sklad_for_edit, "", pid, odebrat,
                        f"Odebráno/prodáno -{odebrat} ks ({sklad_id_to_name[target_sklad_for_edit]})"
                    ])
                    clear_cache()
                    st.rerun()

# --- POMOCNÁ FUNKCE PRO VYKRESLENÍ E-SHOPOVÉ MŘÍŽKY KARET ---
def render_product_grid(df_products, stock_map_for_badge, target_sklad_for_edit, key_prefix, cols_count=4):
    if df_products.empty:
        st.info("Žádné produkty k zobrazení.")
        return

    rows_list = list(df_products.iterrows())
    for i in range(0, len(rows_list), cols_count):
        cols = st.columns(cols_count)
        for j in range(cols_count):
            if i + j < len(rows_list):
                _, prod = rows_list[i + j]
                pid = str(prod["produkt_id"])
                nazev = str(prod["nazev"])
                gramaz = str(prod["varianta_gramaz"])
                img_url = str(prod.get("obrazek_url", "")).strip()
                cena_ks = float(prod["cena"]) if str(prod["cena"]).replace(".", "", 1).isdigit() else 0.0
                ks_info = stock_map_for_badge.get(pid, None)

                with cols[j]:
                    with st.container(border=True):
                        if img_url:
                            st.image(img_url, use_container_width=True)
                        else:
                            st.markdown("<div style='height:140px;display:flex;align-items:center;justify-content:center;font-size:48px;'>📦</div>", unsafe_allow_html=True)

                        st.markdown(f"**{nazev}**")
                        st.caption(f"{gramaz} • **{cena_ks:,.0f} Kč**".replace(",", " "))

                        if ks_info is not None:
                            if ks_info > 0:
                                st.success(f"Skladem: **{ks_info} ks**")
                            else:
                                st.warning("Není skladem")

                        if st.button("🔍 Detail / Upravit", key=f"{key_prefix}_btn_{pid}", use_container_width=True):
                            show_product_modal(pid, target_sklad_for_edit)

# --- ZÁLOŽKY ---
cart_badge = f" ({len(st.session_state['cart'])})" if st.session_state["cart"] else ""
if role == "admin":
    tabs = st.tabs([
        "📦 Správa skladů (Mřížka)",
        "👀 Přehled všech skladů & Poptat",
        "📖 Katalog e-shopu (Mřížka)",
        "⚙️ Nastavení a Import"
    ])
else:
    tabs = st.tabs([
        "📦 Můj sklad (Mřížka)",
        f"👀 Ostatní sklady & Poptat{cart_badge}",
        "📖 Katalog e-shopu & Poptávky"
    ])

# ==============================================================================
# ZÁLOŽKA 1: 📦 MŮJ SKLAD (E-SHOPOVÁ MŘÍŽKA + RYCHLÉ ODEBRÁNÍ)
# ==============================================================================
with tabs[0]:
    if df_sklady.empty or df_katalog.empty:
        st.info("Zatím nejsou založené žádné sklady nebo produkty.")
    else:
        if role == "admin":
            active_sklad_id = st.selectbox(
                "Vyberte sklad ke správě:",
                list(sklad_id_to_name.keys()),
                format_func=lambda x: sklad_id_to_name[x],
                key="admin_active_sklad"
            )
        else:
            active_sklad_id = my_sklad_id

        st.markdown(f"#### 📦 Zboží na skladě: {sklad_id_to_name[active_sklad_id]}")
        st.caption("Kliknutím na **🔍 Detail / Upravit** u libovolné fotky můžete kusy rychle odebrat (prodáno) nebo přidat.")

        my_zasoby = df_zasoby[(df_zasoby["sklad_id"].astype(str) == active_sklad_id) & (pd.to_numeric(df_zasoby["pocet"], errors="coerce").fillna(0) > 0)].copy()

        if my_zasoby.empty:
            st.info("Na tomto skladu zatím nemáte žádné zboží. Přejděte do záložky **📖 Katalog e-shopu**, klikněte na produkt a naskladněte si ho.")
        else:
            search_my = st.text_input("🔎 Najít na mém skladu:", placeholder="Napište název produktu...", key="search_my_grid")
            my_stock_map = {str(r["produkt_id"]): int(r["pocet"]) for _, r in my_zasoby.iterrows()}
            df_my_prods = df_katalog[df_katalog["produkt_id"].astype(str).isin(my_stock_map.keys())].copy()

            if search_my:
                ql = search_my.lower()
                df_my_prods = df_my_prods[
                    df_my_prods["nazev"].astype(str).str.lower().str.contains(ql) |
                    df_my_prods["varianta_gramaz"].astype(str).str.lower().str.contains(ql)
                ]

            celkem_hodnota = 0.0
            for _, pr in df_my_prods.iterrows():
                c_ks = float(pr["cena"]) if str(pr["cena"]).replace(".", "", 1).isdigit() else 0.0
                celkem_hodnota += c_ks * my_stock_map.get(str(pr["produkt_id"]), 0)

            st.metric("💰 Celková hodnota zboží na mém skladu", f"{celkem_hodnota:,.0f} Kč".replace(",", " "))
            render_product_grid(df_my_prods, my_stock_map, active_sklad_id, key_prefix="my_grid", cols_count=4)

# ==============================================================================
# ZÁLOŽKA 2: 👀 OSTATNÍ SKLADY & POPTAT OD KOLEGY
# ==============================================================================
with tabs[1]:
    st.subheader("👀 Co mají na skladě kolegové")
    other_sklady = {sid: sname for sid, sname in sklad_id_to_name.items() if sid != my_sklad_id}

    if not other_sklady:
        st.info("Zatím nejsou založeny žádné další sklady.")
    else:
        sel_other_sklad = st.selectbox(
            "Vyberte sklad kolegy, na který se chcete podívat:",
            list(other_sklady.keys()),
            format_func=lambda x: other_sklady[x],
            key="view_other_sklad_sel"
        )
        cilovy_email = sklad_id_to_email.get(sel_other_sklad, "")
        cilovy_spravce = sklad_id_to_spravce.get(sel_other_sklad, "")

        other_zasoby = df_zasoby[(df_zasoby["sklad_id"].astype(str) == sel_other_sklad) & (pd.to_numeric(df_zasoby["pocet"], errors="coerce").fillna(0) > 0)].copy()
        if other_zasoby.empty:
            st.info(f"Na skladu **{other_sklady[sel_other_sklad]}** momentálně nic není.")
        else:
            other_stock_map = {str(r["produkt_id"]): int(r["pocet"]) for _, r in other_zasoby.iterrows()}
            df_other_prods = df_katalog[df_katalog["produkt_id"].astype(str).isin(other_stock_map.keys())].copy()

            # Zobrazení mřížky kolegy (bez práva úprav cizího skladu -> target_sklad_for_edit=None)
            render_product_grid(df_other_prods, other_stock_map, target_sklad_for_edit=None, key_prefix="other_grid", cols_count=4)

            st.divider()
            st.subheader(f"🛒 Poptat zboží od: {cilovy_spravce}")
            prod_map_f = {
                str(r["produkt_id"]): f"{r['nazev']} – {r['varianta_gramaz']} (má skladem: {other_stock_map[str(r['produkt_id'])]} ks)"
                for _, r in df_other_prods.iterrows()
            }
            c_p1, c_p2, c_p3 = st.columns([3, 1, 1])
            with c_p1:
                sel_cart_pid = st.selectbox("Vyberte produkt:", list(prod_map_f.keys()), format_func=lambda x: prod_map_f[x], index=None, placeholder="Začněte psát název...")
            with c_p2:
                cart_ks = st.number_input("Kusů:", min_value=1, value=1, step=1, key="cart_ks_input")
            with c_p3:
                st.write("")
                st.write("")
                if st.button("➕ Do košíku", use_container_width=True):
                    if sel_cart_pid:
                        st.session_state["cart"].append({"produkt_id": sel_cart_pid, "nazev": prod_id_to_name[sel_cart_pid], "pocet": cart_ks})
                        st.rerun()

            if st.session_state["cart"]:
                st.write("**Vybrané položky k poptání:**")
                for idx, item in enumerate(st.session_state["cart"]):
                    cc1, cc2 = st.columns([4, 1])
                    with cc1:
                        st.write(f"• **{item['nazev']}** — **{item['pocet']} ks**")
                    with cc2:
                        if st.button("🗑️ Odebrat", key=f"rm_c_{idx}"):
                            st.session_state["cart"].pop(idx)
                            st.rerun()

                poznamka = st.text_input("Zpráva pro kolegu (volitelné):", placeholder="Např. Vyzvednu si to zítra odpoledne.")
                if st.button(f"📨 Odeslat poptávku správci ({cilovy_spravce})", type="primary"):
                    odkud_pro_zaznam = my_sklad_id or ""
                    kdo_zada = sklad_id_to_name.get(my_sklad_id, "Administrátor")
                    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

                    rows_ins = []
                    email_lines = [f"Ahoj {cilovy_spravce},\n", f"{kdo_zada} má zájem o následující zboží z tvého skladu:\n"]
                    for item in st.session_state["cart"]:
                        rows_ins.append([
                            str(uuid.uuid4())[:8], now_str, "ZADOST", "CEKA", sel_other_sklad, odkud_pro_zaznam,
                            item["produkt_id"], item["pocet"], f"Zájemce: {kdo_zada} | {poznamka}"
                        ])
                        email_lines.append(f"• {item['nazev']} — {item['pocet']} ks")

                    if poznamka.strip():
                        email_lines.append(f"\nZpráva: {poznamka.strip()}")

                    append_rows_to_sheet("Zadosti_a_Historie", rows_ins)
                    sent = send_email_to_recipient(cilovy_email, f"📦 Poptávka zboží od: {kdo_zada}", "\n".join(email_lines))
                    st.session_state["cart"] = []
                    clear_cache()
                    if sent:
                        st.success(f"✅ Poptávka odeslána na e-mail ({cilovy_email})!")
                    else:
                        st.success("✅ Poptávka uložena do systému!")
                    st.rerun()

# ==============================================================================
# ZÁLOŽKA 3: 📖 KATALOG E-SHOPU (E-SHOPOVÁ MŘÍŽKA) & POTVRZENÍ POPTÁVEK
# ==============================================================================
with tabs[2]:
    # Příchozí poptávky pro můj sklad
    if not df_historie.empty:
        ceka_df = df_historie[df_historie["stav"] == "CEKA"]
        if role == "manager" and my_sklad_id:
            ceka_df = ceka_df[ceka_df["odkud_sklad_id"].astype(str) == my_sklad_id]

        if not ceka_df.empty:
            st.subheader("🔔 Někdo poptává zboží z vašeho skladu")
            for _, row in ceka_df.iterrows():
                zid = str(row["zaznam_id"])
                p_name = prod_id_to_name.get(str(row["produkt_id"]), str(row["produkt_id"]))
                pocet = int(row["pocet"])
                with st.container(border=True):
                    c1, c2, c3 = st.columns([3, 1, 1])
                    with c1:
                        st.markdown(f"**{p_name}** — **{pocet} ks**")
                        st.caption(row["poznamka"])
                    with c2:
                        if st.button("✅ Předáno (odečíst)", key=f"ok_{zid}", type="primary"):
                            update_stock(row["odkud_sklad_id"], row["produkt_id"], -pocet, set_exact=False)
                            if str(row["kam_sklad_id"]).strip():
                                update_stock(row["kam_sklad_id"], row["produkt_id"], pocet, set_exact=False)
                            sh = get_spreadsheet()
                            ws_h = sh.worksheet("Zadosti_a_Historie")
                            cell = ws_h.find(zid)
                            if cell:
                                ws_h.update_cell(cell.row, 4, "SCHVALENO")
                            clear_cache()
                            st.success("Předáno a odečteno ze skladu!")
                            st.rerun()
                    with c3:
                        if st.button("❌ Odmítnout", key=f"no_{zid}"):
                            sh = get_spreadsheet()
                            ws_h = sh.worksheet("Zadosti_a_Historie")
                            cell = ws_h.find(zid)
                            if cell:
                                ws_h.update_cell(cell.row, 4, "ZAMITNUTO")
                            clear_cache()
                            st.rerun()
            st.divider()

    st.subheader("📖 Katalog e-shopu Nový Dvůr")
    st.caption("Kliknutím na **🔍 Detail / Upravit** si zobrazíte informace o produktu a můžete si ho rovnou naskladnit na svůj sklad.")

    ck1, ck2 = st.columns([2, 1])
    with ck1:
        kat_q = st.text_input("🔎 Hledat produkt:", placeholder="Název nebo gramáž...", key="kat_q_grid")
    with ck2:
        kat_list = ["Všechny kategorie"] + sorted(df_katalog["kategorie"].dropna().unique().tolist())
        kat_sel = st.selectbox("Kategorie:", kat_list, key="kat_cat_grid")

    df_k_show = df_katalog.copy()
    if kat_q:
        ql = kat_q.lower()
        df_k_show = df_k_show[
            df_k_show["nazev"].astype(str).str.lower().str.contains(ql) |
            df_k_show["varianta_gramaz"].astype(str).str.lower().str.contains(ql)
        ]
    if kat_sel != "Všechny kategorie":
        df_k_show = df_k_show[df_k_show["kategorie"] == kat_sel]

    # Určení cílového skladu pro naskladnění z katalogu
    target_for_kat = my_sklad_id if role == "manager" else (list(sklad_id_to_name.keys())[0] if sklad_id_to_name else None)
    
    # Mapa mého skladu pro zobrazení štítku u karet v katalogu
    my_badge_map = {}
    if target_for_kat:
        z_sub = df_zasoby[df_zasoby["sklad_id"].astype(str) == target_for_kat]
        my_badge_map = {str(r["produkt_id"]): int(r["pocet"]) for _, r in z_sub.iterrows() if int(r["pocet"]) > 0}

    st.write(f"Zobrazeno produktů: **{len(df_k_show)}**")
    render_product_grid(df_k_show, my_badge_map, target_for_kat, key_prefix="kat_grid", cols_count=4)

# ==============================================================================
# ZÁLOŽKA 4 (POUZE ADMIN): ⚙️ NASTAVENÍ SKLADŮ A IMPORT Z E-SHOPU
# ==============================================================================
if role == "admin":
    with tabs[3]:
        col_s1, col_s2 = st.columns(2)
        with col_s1:
            st.subheader("🏢 Založit nový sklad (s vlastním heslem správce)")
            with st.form("form_new_sklad"):
                s_nazev = st.text_input("Název skladu *", placeholder="Např. Sklad Brno")
                s_spravce = st.text_input("Jméno správce *", placeholder="Např. Pepa")
                s_email = st.text_input("E-mail správce *", placeholder="pepa@email.cz")
                s_heslo = st.text_input("Přihlašovací heslo pro tohoto správce *", placeholder="Např. pepa123")
                if st.form_submit_button("Vytvořit sklad", type="primary"):
                    if s_nazev.strip() and s_heslo.strip():
                        new_sid = f"SKL-{str(uuid.uuid4())[:6].upper()}"
                        append_row_to_sheet("Sklady", [new_sid, s_nazev.strip(), s_spravce.strip(), s_email.strip(), s_heslo.strip()])
                        clear_cache()
                        st.success(f"Sklad '{s_nazev}' vytvořen!")
                        st.rerun()
                    else:
                        st.error("Vyplňte název skladu a přihlašovací heslo.")

            if not df_sklady.empty:
                st.write("**Existující sklady a přístupová hesla:**")
                st.dataframe(df_sklady, use_container_width=True, hide_index=True)

        with col_s2:
            st.subheader("🌐 Hromadný import z e-shopu Nový Dvůr")
            shop_input = st.text_input("URL e-shopu nebo kategorie", value="https://obchod.novydvur.cz/")
            if st.button("🚀 Spustit import produktů", type="primary"):
                with st.spinner("Stahuji produkty z e-shopu..."):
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
                                    pid, item["kod_produktu"], item["nazev"], item["varianta_gramaz"],
                                    item["kategorie"], item["cena"], 0, item["obrazek_url"], item["url_zdroj"]
                                ])
                                existing_keys.add(key)
                        if rows_to_add:
                            ws_kat.append_rows(rows_to_add)
                        clear_cache()
                        st.success(f"Hotovo! Naimportováno **{len(rows_to_add)}** nových položek.")
                        st.rerun()
