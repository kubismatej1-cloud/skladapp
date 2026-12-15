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

# --- ODESÍLÁNÍ E-MAILOVÝCH OZNÁMENÍ KONKRÉTNÍMU SPRÁVCI ---
def send_email_to_recipient(recipient_email, subject, body_text):
    """Odešle e-mail konkrétnímu správci skladu (případně kopii adminovi)."""
    sender = st.secrets.get("email_sender", "")
    app_password = st.secrets.get("email_app_password", "")
    admin_cc = st.secrets.get("email_receiver", "")

    if not sender or not app_password or not recipient_email:
        return False

    try:
        msg = MIMEMultipart()
        msg["From"] = f"Sklad Nový Dvůr <{sender}>"
        msg["To"] = recipient_email
        if admin_cc and admin_cc != recipient_email:
            msg["Cc"] = admin_cc
        msg["Subject"] = subject
        msg.attach(MIMEText(body_text, "plain", "utf-8"))

        recipients = [recipient_email]
        if admin_cc and admin_cc != recipient_email:
            recipients.append(admin_cc)

        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10) as server:
            server.login(sender, app_password)
            server.sendmail(sender, recipients, msg.as_string())
        return True
    except Exception as e:
        st.toast(f"Poznámka: E-mail se nepodařilo odeslat ({e})", icon="⚠️")
        return False

# --- KONTROLA A VYTVOŘENÍ LISTŮ ---
SCHEMA = {
    "Sklady": ["sklad_id", "nazev", "spravce", "email_spravce"],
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
            # Doplnění sloupce email_spravce, pokud existuje starší verze listu
            ws = sh.worksheet("Sklady")
            row1 = ws.row_values(1)
            if "email_spravce" not in row1:
                ws.update_cell(1, 4, "email_spravce")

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

# --- SCRAPER PRO OBCHOD.NOVYDVUR.CZ ---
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
                for p_link in c_soup.select(".product .name, .p-in a.name, [data-testid='productCardName'], .products-block .p a.image"):
                    href = p_link.get("href")
                    if href:
                        product_urls.add(urljoin(base_url, href))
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
if "cart" not in st.session_state:
    st.session_state["cart"] = []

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
    role_badge = "🔑 Administrátor" if role == "admin" else "👤 Běžný uživatel (čtení a poptávky od správců)"
    st.title("📦 Sdílený sklad – Nový Dvůr")
    st.caption(f"Přihlášen jako: **{role_badge}**")
with col_h2:
    st.write("")
    if st.button("Odhlásit se"):
        st.session_state["role"] = None
        st.session_state["cart"] = []
        st.rerun()

data = load_all_data()
df_sklady = data["Sklady"]
df_katalog = data["Katalog"]
df_zasoby = data["Zasoby"]
df_historie = data["Zadosti_a_Historie"]

# Mapování ID skladů na názvy a e-maily správců
sklad_id_to_name = {}
sklad_id_to_email = {}
sklad_id_to_spravce = {}
for _, r in df_sklady.iterrows():
    sid = str(r["sklad_id"])
    spravce = str(r.get("spravce", "")).strip()
    email = str(r.get("email_spravce", "")).strip()
    sklad_id_to_name[sid] = f"{r['nazev']} ({spravce})" if spravce else r["nazev"]
    sklad_id_to_email[sid] = email
    sklad_id_to_spravce[sid] = spravce or r["nazev"]

prod_id_to_name = {str(r["produkt_id"]): f"{r['nazev']} ({r['varianta_gramaz']})" for _, r in df_katalog.iterrows()}

if role == "admin" and not df_historie.empty:
    ceka_count = len(df_historie[df_historie["stav"] == "CEKA"])
    if ceka_count > 0:
        st.warning(f"🔔 V systému je **{ceka_count}** nevyřízených žádostí mezi sklady! Vyřídíte je v záložce **Žádosti a historie**.")

if role == "admin":
    tabs = st.tabs([
        "🔍 Přehled skladu a Kdo co má",
        "📥 Naskladnit zboží",
        "🔄 Žádosti a historie",
        "⚙️ Správa skladů a Katalogu"
    ])
else:
    cart_badge = f" ({len(st.session_state['cart'])})" if st.session_state["cart"] else ""
    tabs = st.tabs([
        "🔍 Přehled dostupnosti (Kdo co má)",
        f"🛒 Poptat zboží od správce{cart_badge}",
        "📜 Přehled odeslaných žádostí"
    ])

# ==============================================================================
# ZÁLOŽKA 1: PŘEHLED SKLADU A KATALOGU (KDO CO MÁ)
# ==============================================================================
with tabs[0]:
    st.subheader("Přehled dostupnosti – kdo co má na skladě")
    
    if df_katalog.empty:
        st.info("Katalog je zatím prázdný. Administrátor musí nejprve naimportovat nebo přidat produkty.")
    else:
        view_mode = st.radio(
            "Způsob zobrazení:",
            ["📋 Přehledná tabulka (Kdo co má na skladě)", "🖼️ Karty produktů s fotkami"],
            horizontal=True
        )

        f_col1, f_col2, f_col3 = st.columns([2, 1, 1])
        with f_col1:
            search_q = st.text_input("🔎 Hledat produkt (název, kód, gramáž)...", placeholder="Začněte psát název, např. hořčice...")
        with f_col2:
            kategorie_list = ["Všechny kategorie"] + sorted(df_katalog["kategorie"].dropna().unique().tolist())
            sel_kat = st.selectbox("Kategorie", kategorie_list)
        with f_col3:
            sklad_options = {"ALL": "Všechny sklady dohromady"}
            sklad_options.update(sklad_id_to_name)
            sel_sklad = st.selectbox("Filtrovat podle skladu", list(sklad_options.keys()), format_func=lambda x: sklad_options[x])

        only_in_stock = st.checkbox("✅ Zobrazit pouze položky, které jsou reálně skladem (počet > 0)", value=True)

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

        table_rows = []
        celkova_hodnota_skladu = 0.0

        for _, prod in filtered.iterrows():
            pid = str(prod["produkt_id"])
            cena_ks = float(prod["cena"]) if str(prod["cena"]).replace(".", "", 1).isdigit() else 0.0
            min_lim = int(prod["min_limit"]) if str(prod["min_limit"]).isdigit() else 0

            prod_zasoby = df_zasoby[df_zasoby["produkt_id"].astype(str) == pid]
            
            sklad_counts = {}
            for sid, s_label in sklad_options.items():
                if sid == "ALL":
                    continue
                z_row = prod_zasoby[prod_zasoby["sklad_id"].astype(str) == sid]
                sklad_counts[s_label] = int(pd.to_numeric(z_row["pocet"], errors="coerce").fillna(0).sum())

            if sel_sklad == "ALL":
                pocet = sum(sklad_counts.values())
            else:
                pocet = sklad_counts.get(sklad_options[sel_sklad], 0)

            if only_in_stock and pocet <= 0:
                continue

            hodnota_polozky = pocet * cena_ks
            celkova_hodnota_skladu += hodnota_polozky

            row_dict = {
                "Název produktu": prod["nazev"],
                "Gramáž / Varianta": prod["varianta_gramaz"],
                "Kategorie": prod["kategorie"],
                "Kód": prod["kod_produktu"],
                "Cena/ks (Kč)": cena_ks,
                "Celkem ks": pocet,
                "Hodnota (Kč)": hodnota_polozky,
                "_pid": pid,
                "_img": prod["obrazek_url"],
                "_min_lim": min_lim,
                "_sklad_counts": sklad_counts
            }
            for s_label, cnt in sklad_counts.items():
                row_dict[s_label] = cnt

            table_rows.append(row_dict)

        st.write(f"Zobrazeno položek: **{len(table_rows)}**")

        if view_mode == "📋 Přehledná tabulka (Kdo co má na skladě)":
            if not table_rows:
                st.info("Na vybraném skladu zatím nic není (pro zobrazení celého prázdného katalogu odškrtněte políčko výše).")
            else:
                df_display = pd.DataFrame(table_rows)
                cols_to_show = [c for c in df_display.columns if not c.startswith("_")]
                st.dataframe(df_display[cols_to_show], use_container_width=True, hide_index=True)
                
                csv_data = df_display[cols_to_show].to_csv(index=False, sep=";").encode("utf-8-sig")
                st.download_button(
                    label="📥 Stáhnout tento přehled do Excelu (CSV)",
                    data=csv_data,
                    file_name=f"prehled_skladu_{datetime.now().strftime('%Y-%m-%d')}.csv",
                    mime="text/csv"
                )
        else:
            st.divider()
            for r in table_rows:
                rozpis_list = [f"{k}: **{v} ks**" for k, v in r["_sklad_counts"].items() if v > 0]
                detail_text = " | ".join(rozpis_list) if rozpis_list else "Není skladem na žádném skladu"

                c_img, c_info, c_qty, c_price = st.columns([1, 3, 2, 2])
                with c_img:
                    if r["_img"]:
                        st.image(r["_img"], width=80)
                    else:
                        st.write("📦")
                with c_info:
                    st.markdown(f"**{r['Název produktu']}** ({r['Gramáž / Varianta']})")
                    st.caption(f"Kód: `{r['Kód']}` | Kategorie: {r['Kategorie']}")
                    st.caption(detail_text)
                with c_qty:
                    if r["_min_lim"] > 0 and r["Celkem ks"] <= r["_min_lim"]:
                        st.error(f"⚠️ Skladem: **{r['Celkem ks']} ks** (Limit: {r['_min_lim']})")
                    elif r["Celkem ks"] > 0:
                        st.success(f"✅ Skladem: **{r['Celkem ks']} ks**")
                    else:
                        st.warning("⭕ Skladem: **0 ks**")
                with c_price:
                    st.write(f"Cena/ks: **{r['Cena/ks (Kč)']:,.0f} Kč**".replace(",", " "))
                    st.write(f"Hodnota: **{r['Hodnota (Kč)']:,.0f} Kč**".replace(",", " "))
                st.divider()

        st.metric("💰 Celková finanční hodnota zobrazených zásob", f"{celkova_hodnota_skladu:,.0f} Kč".replace(",", " "))

# ==============================================================================
# PRO ADMINISTRÁTORA
# ==============================================================================
if role == "admin":
    with tabs[1]:
        st.subheader("📥 Rychlé naskladnění zboží (s automatickým vyhledáváním)")
        if df_sklady.empty or df_katalog.empty:
            st.warning("Nejprve založte alespoň jeden sklad a přidejte nebo naimportujte produkty v záložce Nastavení.")
        else:
            col_n1, col_n2 = st.columns([1, 2])
            with col_n1:
                target_sklad = st.selectbox("1. Vyberte cílový sklad:", list(sklad_id_to_name.keys()), format_func=lambda x: sklad_id_to_name[x], key="nasklad_sklad")
            with col_n2:
                prod_options = {}
                for _, r in df_katalog.iterrows():
                    kod_txt = f" [{r['kod_produktu']}]" if r.get("kod_produktu") else ""
                    prod_options[str(r["produkt_id"])] = f"{r['nazev']} – {r['varianta_gramaz']}{kod_txt}"
                
                selected_pid = st.selectbox(
                    "2. Klikněte a začněte psát název produktu (automaticky našeptává):",
                    list(prod_options.keys()),
                    format_func=lambda x: prod_options[x],
                    index=None,
                    placeholder="Začněte psát např. hořčice, 200 g..."
                )

            if selected_pid:
                prod_row = df_katalog[df_katalog["produkt_id"].astype(str) == selected_pid].iloc[0]
                cena_ks = float(prod_row["cena"]) if str(prod_row["cena"]).replace(".", "", 1).isdigit() else 0.0
                
                cur_z = df_zasoby[(df_zasoby["sklad_id"].astype(str) == target_sklad) & (df_zasoby["produkt_id"].astype(str) == selected_pid)]
                cur_pocet = int(cur_z["pocet"].iloc[0]) if not cur_z.empty else 0

                with st.container(border=True):
                    c_p1, c_p2, c_p3 = st.columns([1, 3, 2])
                    with c_p1:
                        if prod_row["obrazek_url"]:
                            st.image(prod_row["obrazek_url"], width=90)
                        else:
                            st.write("📦")
                    with c_p2:
                        st.markdown(f"### {prod_row['nazev']} ({prod_row['varianta_gramaz']})")
                        st.write(f"Kategorie: **{prod_row['kategorie']}** | Cena za kus: **{cena_ks:,.0f} Kč**".replace(",", " "))
                        st.info(f"Aktuálně na skladu **{sklad_id_to_name[target_sklad]}**: **{cur_pocet} ks**")
                    with c_p3:
                        mode_nasklad = st.radio("Způsob úpravy:", ["➕ Přičíst kusy", "✏️ Nastavit přesný počet"], key="mode_nasklad")
                        qty_val = st.number_input("Počet kusů:", min_value=0, value=1, step=1, key="qty_single")
                        
                        if st.button("💾 Uložit na sklad", type="primary", use_container_width=True):
                            if mode_nasklad == "➕ Přičíst kusy" and qty_val > 0:
                                update_stock(target_sklad, selected_pid, qty_val, set_exact=False)
                                append_row_to_sheet("Zadosti_a_Historie", [
                                    str(uuid.uuid4())[:8],
                                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                                    "PRIJEM",
                                    "SCHVALENO",
                                    "",
                                    target_sklad,
                                    selected_pid,
                                    qty_val,
                                    f"Naskladnění +{qty_val} ks"
                                ])
                                clear_cache()
                                st.success(f"✅ Přidáno {qty_val} ks na sklad {sklad_id_to_name[target_sklad]}!")
                                st.rerun()
                            elif mode_nasklad == "✏️ Nastavit přesný počet":
                                update_stock(target_sklad, selected_pid, qty_val, set_exact=True)
                                append_row_to_sheet("Zadosti_a_Historie", [
                                    str(uuid.uuid4())[:8],
                                    datetime.now().strftime("%Y-%m-%d %H:%M"),
                                    "INVENTURA",
                                    "SCHVALENO",
                                    "",
                                    target_sklad,
                                    selected_pid,
                                    qty_val,
                                    f"Nastaven přesný stav na {qty_val} ks (původně {cur_pocet} ks)"
                                ])
                                clear_cache()
                                st.success(f"✅ Stav na skladu {sklad_id_to_name[target_sklad]} byl nastaven na {qty_val} ks!")
                                st.rerun()

    with tabs[2]:
        st.subheader("🔄 Čekající žádosti mezi sklady")

        if df_historie.empty:
            st.info("Zatím nebyly vytvořeny žádné žádosti ani pohyby.")
        else:
            ceka_df = df_historie[df_historie["stav"] == "CEKA"]
            if ceka_df.empty:
                st.success("✅ Žádné nevyřízené žádosti nečekají.")
            else:
                for idx, row in ceka_df.iterrows():
                    zid = str(row["zaznam_id"])
                    odkud = sklad_id_to_name.get(str(row["odkud_sklad_id"]), str(row["odkud_sklad_id"]))
                    kam = sklad_id_to_name.get(str(row["kam_sklad_id"]), str(row["kam_sklad_id"]))
                    p_name = prod_id_to_name.get(str(row["produkt_id"]), str(row["produkt_id"]))
                    pocet = int(row["pocet"])

                    with st.container(border=True):
                        c1, c2, c3 = st.columns([3, 1, 1])
                        with c1:
                            st.markdown(f"🚚 **POPTÁVKA ZBOŽÍ:** {p_name} — **{pocet} ks**")
                            st.write(f"Od koho (zdrojový sklad): **{odkud}** ➡️ Kam: **{kam}**")
                            if row["poznamka"]:
                                st.caption(f"Žadatel / Poznámka: {row['poznamka']}")
                        with c2:
                            if st.button("✅ Schválit a převést", key=f"app_{zid}", type="primary"):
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
                                st.warning("Zamítnuto.")
                                st.rerun()

            st.subheader("📜 Historie všech pohybů")
            hist_display = df_historie.iloc[::-1].copy()
            hist_display["Odkud"] = hist_display["odkud_sklad_id"].astype(str).map(sklad_id_to_name).fillna("")
            hist_display["Kam"] = hist_display["kam_sklad_id"].astype(str).map(sklad_id_to_name).fillna("")
            hist_display["Produkt"] = hist_display["produkt_id"].astype(str).map(prod_id_to_name).fillna(hist_display["produkt_id"])
            st.dataframe(
                hist_display[["datum", "typ", "stav", "Produkt", "pocet", "Odkud", "Kam", "poznamka"]],
                use_container_width=True,
                hide_index=True
            )

    with tabs[3]:
        col_s1, col_s2 = st.columns(2)
        
        with col_s1:
            st.subheader("🏢 Založit nový sklad (včetně e-mailu správce)")
            with st.form("form_new_sklad"):
                s_nazev = st.text_input("Název skladu *", placeholder="Např. Sklad Brno, Prodejna")
                s_spravce = st.text_input("Jméno správce *", placeholder="Např. Pepa Novák")
                s_email = st.text_input("E-mail správce (sem budou chodit poptávky) *", placeholder="pepa@email.cz")
                if st.form_submit_button("Vytvořit sklad", type="primary"):
                    if s_nazev.strip():
                        new_sid = f"SKL-{str(uuid.uuid4())[:6].upper()}"
                        append_row_to_sheet("Sklady", [new_sid, s_nazev.strip(), s_spravce.strip(), s_email.strip()])
                        clear_cache()
                        st.success(f"Sklad '{s_nazev}' (správce: {s_spravce}) byl založen!")
                        st.rerun()
                    else:
                        st.error("Zadejte název skladu.")

            if not df_sklady.empty:
                st.write("**Existující sklady a e-maily správců:**")
                st.dataframe(df_sklady, use_container_width=True, hide_index=True)

            st.divider()
            st.subheader("➕ Přidat produkt ručně")
            with st.form("form_manual_product"):
                m_nazev = st.text_input("Název produktu *", placeholder="Např. Hořčice s medem")
                m_col1, m_col2 = st.columns(2)
                with m_col1:
                    m_varianta = st.text_input("Gramáž / varianta", value="Standard", placeholder="Např. 200 g, 100 ml")
                    m_kategorie = st.text_input("Kategorie", value="Potraviny", placeholder="Např. Hořčice, Kosmetika")
                    m_kod = st.text_input("Kód produktu (volitelné)", placeholder="Např. HOR001")
                with m_col2:
                    m_cena = st.number_input("Cena za kus (Kč)", min_value=0.0, value=0.0, step=1.0)
                    m_limit = st.number_input("Minimální limit zásob (0 = vypnuto)", min_value=0, value=0, step=1)
                    m_img = st.text_input("Odkaz na obrázek (volitelné)", placeholder="https://...")

                if st.form_submit_button("Uložit produkt do katalogu", type="primary"):
                    if m_nazev.strip():
                        new_pid = f"PRD-{str(uuid.uuid4())[:6].upper()}"
                        append_row_to_sheet("Katalog", [
                            new_pid,
                            m_kod.strip(),
                            m_nazev.strip(),
                            m_varianta.strip() or "Standard",
                            m_kategorie.strip() or "Ostatní",
                            m_cena,
                            m_limit,
                            m_img.strip(),
                            ""
                        ])
                        clear_cache()
                        st.success(f"Produkt '{m_nazev}' ({m_varianta}) byl přidán do katalogu!")
                        st.rerun()
                    else:
                        st.error("Vyplňte alespoň název produktu.")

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
                                    0,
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
# PRO BĚŽNÉHO UŽIVATELE (POPTÁVKA PŘÍMO SPRÁVCI, KTERÝ MÁ ZBOŽÍ NA SKLADĚ)
# ==============================================================================
if role == "user":
    with tabs[1]:
        st.subheader("🛒 Poptat zboží od kolegy / správce skladu")
        st.write("Vyberte sklad, ze kterého si chcete zboží vzít. Správci daného skladu přijde upozornění na e-mail.")
        
        if df_sklady.empty or df_katalog.empty:
            st.info("V systému zatím nejsou založené sklady nebo produkty.")
        else:
            # 1. Výběr zdrojového skladu (od koho zboží chci)
            odkud_id = st.selectbox(
                "1. Od koho / z jakého skladu zboží poptáváte:",
                list(sklad_id_to_name.keys()),
                format_func=lambda x: sklad_id_to_name[x],
                key="user_odkud_sklad"
            )
            
            cilovy_email = sklad_id_to_email.get(odkud_id, "")
            cilovy_spravce = sklad_id_to_spravce.get(odkud_id, "")
            if cilovy_email:
                st.caption(f"📧 Poptávka bude odeslána přímo na e-mail správce **{cilovy_spravce}**: `{cilovy_email}`")
            else:
                st.warning(f"⚠️ U skladu **{sklad_id_to_name[odkud_id]}** zatím není vyplněn e-mail správce.")

            # Zobrazíme jen produkty, které má tento správce reálně na skladě (nebo všechny, pokud chce)
            sklad_zasoby = df_zasoby[(df_zasoby["sklad_id"].astype(str) == odkud_id) & (pd.to_numeric(df_zasoby["pocet"], errors="coerce").fillna(0) > 0)]
            dostupne_pids = set(sklad_zasoby["produkt_id"].astype(str).tolist())

            prod_map_filtered = {}
            for _, r in df_katalog.iterrows():
                pid = str(r["produkt_id"])
                if pid in dostupne_pids:
                    ks = int(sklad_zasoby[sklad_zasoby["produkt_id"].astype(str) == pid]["pocet"].iloc[0])
                    prod_map_filtered[pid] = f"{r['nazev']} – {r['varianta_gramaz']} (skladem: {ks} ks)"

            if not prod_map_filtered:
                st.info(f"Na skladu **{sklad_id_to_name[odkud_id]}** momentálně nejsou žádné položky skladem.")
            else:
                with st.container(border=True):
                    st.write("**2. Přidejte požadované položky do košíku:**")
                    c_add1, c_add2, c_add3 = st.columns([3, 1, 1])
                    with c_add1:
                        sel_pid_cart = st.selectbox(
                            "Vyberte produkt (začněte psát název):",
                            list(prod_map_filtered.keys()),
                            format_func=lambda x: prod_map_filtered[x],
                            index=None,
                            placeholder="Začněte psát např. hořčice..."
                        )
                    with c_add2:
                        qty_cart = st.number_input("Počet ks:", min_value=1, value=1, step=1, key="qty_cart")
                    with c_add3:
                        st.write("")
                        st.write("")
                        if st.button("➕ Do košíku", use_container_width=True):
                            if sel_pid_cart:
                                st.session_state["cart"].append({
                                    "produkt_id": sel_pid_cart,
                                    "nazev": prod_id_to_name.get(sel_pid_cart, sel_pid_cart),
                                    "pocet": qty_cart
                                })
                                st.rerun()
                            else:
                                st.warning("Nejprve vyberte produkt.")

            if st.session_state["cart"]:
                st.write("**3. Položky v košíku:**")
                for idx, item in enumerate(st.session_state["cart"]):
                    cc1, cc2 = st.columns([4, 1])
                    with cc1:
                        st.write(f"• **{item['nazev']}** — **{item['pocet']} ks**")
                    with cc2:
                        if st.button("🗑️ Odebrat", key=f"del_cart_{idx}"):
                            st.session_state["cart"].pop(idx)
                            st.rerun()

                st.divider()
                st.write("**4. Odeslání poptávky správci skladu:**")
                with st.form("submit_cart_form"):
                    kam_options = {"": "Osobní odběr / Nepřesouvám na jiný sklad"}
                    for sid, sname in sklad_id_to_name.items():
                        if sid != odkud_id:
                            kam_options[sid] = f"Přesunout na můj sklad: {sname}"

                    kam_id = st.selectbox("Kam zboží půjde:", list(kam_options.keys()), format_func=lambda x: kam_options[x])
                    zadatel_jmeno = st.text_input("Vaše jméno a kontakt (e-mail / telefon) *", placeholder="Např. Franta Novák, 777 123 456")
                    poznamka = st.text_input("Zpráva pro správce (volitelné):", placeholder="Např. Ahoj Pepo, vzal bych si to v pátek.")

                    if st.form_submit_button(f"📨 Odeslat poptávku správci ({cilovy_spravce})", type="primary"):
                        if not zadatel_jmeno.strip():
                            st.error("Vyplňte prosím své jméno a kontakt, ať správce ví, kdo zboží chce.")
                        else:
                            now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
                            full_note = f"Zájemce: {zadatel_jmeno.strip()}" + (f" | {poznamka.strip()}" if poznamka.strip() else "")
                            rows_to_insert = []
                            email_lines = [
                                f"Dobrý den ({cilovy_spravce}),\n",
                                f"uživatel {zadatel_jmeno.strip()} má zájem o následující zboží z vašeho skladu ({sklad_id_to_name[odkud_id]}):\n"
                            ]

                            for item in st.session_state["cart"]:
                                rows_to_insert.append([
                                    str(uuid.uuid4())[:8],
                                    now_str,
                                    "ZADOST",
                                    "CEKA",
                                    odkud_id,
                                    kam_id,
                                    item["produkt_id"],
                                    item["pocet"],
                                    full_note
                                ])
                                email_lines.append(f"• {item['nazev']} — {item['pocet']} ks")

                            email_lines.append(f"\nKam zboží půjde: {kam_options[kam_id]}")
                            if poznamka.strip():
                                email_lines.append(f"Zpráva od zájemce: {poznamka.strip()}")
                            email_lines.append("\nDomluvte se prosím na předání nebo potvrďte přesun v aplikaci Sdílený sklad.")

                            append_rows_to_sheet("Zadosti_a_Historie", rows_to_insert)
                            
                            email_sent = False
                            if cilovy_email:
                                email_sent = send_email_to_recipient(
                                    recipient_email=cilovy_email,
                                    subject=f"📦 Zájem o zboží z vašeho skladu ({zadatel_jmeno.strip()})",
                                    body_text="\n".join(email_lines)
                                )

                            st.session_state["cart"] = []
                            clear_cache()
                            if email_sent:
                                st.success(f"✅ Poptávka byla uložena a správci **{cilovy_spravce}** ({cilovy_email}) byl odeslán e-mail!")
                            else:
                                st.success("✅ Poptávka byla uložena do systému!")
                            st.rerun()

    with tabs[2]:
        st.subheader("📜 Přehled odeslaných poptávek")
        if df_historie.empty:
            st.info("Zatím nebyly odeslány žádné poptávky.")
        else:
            zadosti_df = df_historie[df_historie["typ"] == "ZADOST"].iloc[::-1].copy()
            zadosti_df["Od koho (sklad)"] = zadosti_df["odkud_sklad_id"].astype(str).map(sklad_id_to_name).fillna("-")
            zadosti_df["Kam"] = zadosti_df["kam_sklad_id"].astype(str).map(sklad_id_to_name).fillna("Osobní odběr")
            zadosti_df["Produkt"] = zadosti_df["produkt_id"].astype(str).map(prod_id_to_name).fillna(zadosti_df["produkt_id"])
            st.dataframe(
                zadosti_df[["datum", "stav", "Produkt", "pocet", "Od koho (sklad)", "Kam", "poznamka"]],
                use_container_width=True,
                hide_index=True
            )
