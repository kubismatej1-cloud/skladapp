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
    role_badge = "🔑 Administrátor" if role == "admin" else "👤 Správce skladu"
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

# Mapování ID skladů a produktů na čitelné názvy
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

if not df_historie.empty:
    ceka_count = len(df_historie[df_historie["stav"] == "CEKA"])
    if ceka_count > 0:
        st.info(f"🔔 V systému je **{ceka_count}** nevyřízených poptávek mezi sklady (najdete je v záložce **🔄 Poptávky a historie**).")

# --- DEFINICE ZÁLOŽEK (PŘESNĚ ODDĚLENÉ SEKCE PRO KAŽDÉHO SPRÁVCE) ---
cart_badge = f" ({len(st.session_state['cart'])})" if st.session_state["cart"] else ""
if role == "admin":
    tabs = st.tabs([
        "🏢 Sklady (Kdo co má)",
        "📖 Katalog e-shopu (Naskladnit)",
        f"🛒 Poptat od kolegy{cart_badge}",
        "🔄 Poptávky a historie",
        "⚙️ Správa skladů a Import"
    ])
else:
    tabs = st.tabs([
        "🏢 Sklady (Kdo co má)",
        "📖 Katalog e-shopu (Naskladnit)",
        f"🛒 Poptat od kolegy{cart_badge}",
        "🔄 Poptávky a historie"
    ])

# ==============================================================================
# ZÁLOŽKA 1: 🏢 SKLADY (POUZE REÁLNÉ ZÁSOBY KONKRÉTNÍHO SKLADU NEBO VŠECH SKLADŮ)
# ==============================================================================
with tabs[0]:
    st.subheader("🏢 Sklady – reálné zásoby správců")
    st.caption("Zde vidíte pouze zboží, které je fyzicky naskladněné na vybraném skladu.")

    if df_sklady.empty:
        st.info("Zatím nejsou založené žádné sklady.")
    else:
        col_s_sel, col_s_search, col_s_view = st.columns([2, 2, 1])
        with col_s_sel:
            sklad_filter_opts = {"ALL": "🌐 Všechny sklady dohromady"}
            sklad_filter_opts.update(sklad_id_to_name)
            vybrany_sklad = st.selectbox(
                "Vyberte sklad, který chcete zkontrolovat:",
                list(sklad_filter_opts.keys()),
                format_func=lambda x: sklad_filter_opts[x],
                key="tab1_sklad_sel"
            )
        with col_s_search:
            search_sklad_q = st.text_input("🔎 Hledat na vybraném skladu:", placeholder="Název nebo gramáž...", key="tab1_search")
        with col_s_view:
            view_sklad_mode = st.radio("Zobrazení:", ["📋 Tabulka", "🖼️ Karty"], horizontal=True, key="tab1_view")

        zasoby_pozitivni = df_zasoby[pd.to_numeric(df_zasoby["pocet"], errors="coerce").fillna(0) > 0].copy()
        if vybrany_sklad != "ALL":
            zasoby_pozitivni = zasoby_pozitivni[zasoby_pozitivni["sklad_id"].astype(str) == vybrany_sklad]

        if zasoby_pozitivni.empty:
            st.warning(f"Na skladu **{sklad_filter_opts[vybrany_sklad]}** momentálně není naskladněné žádné zboží. Naskladníte ho v záložce **📖 Katalog e-shopu (Naskladnit)**.")
        else:
            stock_rows = []
            celkova_hodnota = 0.0
            katalog_map = {str(r["produkt_id"]): r for _, r in df_katalog.iterrows()}

            unique_pids = zasoby_pozitivni["produkt_id"].astype(str).unique()
            for pid in unique_pids:
                prod = katalog_map.get(pid)
                if prod is None:
                    continue

                nazev = str(prod["nazev"])
                gramaz = str(prod["varianta_gramaz"])
                kat = str(prod["kategorie"])
                kod = str(prod["kod_produktu"])
                cena_ks = float(prod["cena"]) if str(prod["cena"]).replace(".", "", 1).isdigit() else 0.0

                if search_sklad_q:
                    ql = search_sklad_q.lower()
                    if ql not in nazev.lower() and ql not in gramaz.lower() and ql not in kod.lower():
                        continue

                p_z = zasoby_pozitivni[zasoby_pozitivni["produkt_id"].astype(str) == pid]
                celkem_ks = int(pd.to_numeric(p_z["pocet"], errors="coerce").fillna(0).sum())
                hodnota = celkem_ks * cena_ks
                celkova_hodnota += hodnota

                rozpis_dict = {}
                rozpis_text_list = []
                for sid, sname in sklad_id_to_name.items():
                    s_row = p_z[p_z["sklad_id"].astype(str) == sid]
                    cnt = int(pd.to_numeric(s_row["pocet"], errors="coerce").fillna(0).sum())
                    rozpis_dict[sname] = cnt
                    if cnt > 0:
                        rozpis_text_list.append(f"{sname}: **{cnt} ks**")

                row_item = {
                    "Produkt": nazev,
                    "Gramáž / Varianta": gramaz,
                    "Kategorie": kat,
                    "Celkem ks": celkem_ks,
                    "Cena/ks (Kč)": cena_ks,
                    "Hodnota (Kč)": hodnota,
                    "_img": prod["obrazek_url"],
                    "_kod": kod,
                    "_rozpis_text": " | ".join(rozpis_text_list)
                }
                if vybrany_sklad == "ALL":
                    for sname, cnt in rozpis_dict.items():
                        row_item[sname] = cnt

                stock_rows.append(row_item)

            st.write(f"Položek na skladu: **{len(stock_rows)}**")

            if view_sklad_mode == "📋 Tabulka":
                df_st = pd.DataFrame(stock_rows)
                show_cols = [c for c in df_st.columns if not c.startswith("_")]
                st.dataframe(df_st[show_cols], use_container_width=True, hide_index=True)

                csv_data = df_st[show_cols].to_csv(index=False, sep=";").encode("utf-8-sig")
                st.download_button(
                    label="📥 Stáhnout stav skladu do Excelu (CSV)",
                    data=csv_data,
                    file_name=f"sklad_{datetime.now().strftime('%Y-%m-%d')}.csv",
                    mime="text/csv"
                )
            else:
                st.divider()
                for r in stock_rows:
                    c1, c2, c3, c4 = st.columns([1, 3, 2, 2])
                    with c1:
                        if r["_img"]:
                            st.image(r["_img"], width=75)
                        else:
                            st.write("📦")
                    with c2:
                        st.markdown(f"**{r['Produkt']}** ({r['Gramáž / Varianta']})")
                        st.caption(f"Kategorie: {r['Kategorie']} | Kód: `{r['_kod']}`")
                        st.caption(r["_rozpis_text"])
                    with c3:
                        st.success(f"✅ Skladem: **{r['Celkem ks']} ks**")
                    with c4:
                        st.write(f"Cena/ks: **{r['Cena/ks (Kč)']:,.0f} Kč**".replace(",", " "))
                        st.write(f"Hodnota: **{r['Hodnota (Kč)']:,.0f} Kč**".replace(",", " "))
                    st.divider()

            st.metric("💰 Celková hodnota zboží na zobrazeném skladu", f"{celkova_hodnota:,.0f} Kč".replace(",", " "))

# ==============================================================================
# ZÁLOŽKA 2: 📖 KATALOG E-SHOPU (PRO KAŽDÉHO SPRÁVCE K NASKLADNĚNÍ A PŘEHLEDU)
# ==============================================================================
with tabs[1]:
    st.subheader("📖 Katalog e-shopu Nový Dvůr – Naskladnění na svůj sklad")
    st.caption("Zde vidíte všechny produkty, které lze objednat z velkého e-shopu. Každý správce si zde může rovnou nahrát nebo upravit stav zboží na svém skladu.")

    if df_sklady.empty or df_katalog.empty:
        st.info("Nejprve je potřeba mít založený alespoň jeden sklad a naimportovaný katalog.")
    else:
        # Horní panel pro rychlé naskladnění (přístupné všem správcům!)
        with st.container(border=True):
            st.markdown("#### 📥 Nahrát / upravit zboží na mém skladu")
            col_n1, col_n2 = st.columns([1, 2])
            with col_n1:
                target_sklad = st.selectbox(
                    "1. Vyberte váš sklad:",
                    list(sklad_id_to_name.keys()),
                    format_func=lambda x: sklad_id_to_name[x],
                    key="nasklad_sklad_all"
                )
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
                    placeholder="Začněte psát např. hořčice, 200 g...",
                    key="nasklad_prod_all"
                )

            if selected_pid:
                prod_row = df_katalog[df_katalog["produkt_id"].astype(str) == selected_pid].iloc[0]
                cena_ks = float(prod_row["cena"]) if str(prod_row["cena"]).replace(".", "", 1).isdigit() else 0.0
                
                cur_z = df_zasoby[(df_zasoby["sklad_id"].astype(str) == target_sklad) & (df_zasoby["produkt_id"].astype(str) == selected_pid)]
                cur_pocet = int(cur_z["pocet"].iloc[0]) if not cur_z.empty else 0

                st.divider()
                c_p1, c_p2, c_p3 = st.columns([1, 3, 2])
                with c_p1:
                    if prod_row["obrazek_url"]:
                        st.image(prod_row["obrazek_url"], width=85)
                    else:
                        st.write("📦")
                with c_p2:
                    st.markdown(f"**{prod_row['nazev']}** ({prod_row['varianta_gramaz']})")
                    st.write(f"Kategorie: {prod_row['kategorie']} | Cena na e-shopu: **{cena_ks:,.0f} Kč**".replace(",", " "))
                    st.info(f"Aktuální stav na skladu **{sklad_id_to_name[target_sklad]}**: **{cur_pocet} ks**")
                with c_p3:
                    mode_nasklad = st.radio("Akce:", ["➕ Přidat kusy", "✏️ Nastavit přesný počet (inventura)"], key="mode_nasklad_all")
                    qty_val = st.number_input("Počet kusů:", min_value=0, value=1, step=1, key="qty_single_all")
                    
                    if st.button("💾 Uložit na sklad", type="primary", use_container_width=True, key="btn_save_stock_all"):
                        if mode_nasklad == "➕ Přidat kusy" and qty_val > 0:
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
                                f"Naskladnění +{qty_val} ks ({sklad_id_to_name[target_sklad]})"
                            ])
                            clear_cache()
                            st.success(f"✅ Přidáno {qty_val} ks na sklad {sklad_id_to_name[target_sklad]}!")
                            st.rerun()
                        elif mode_nasklad == "✏️ Nastavit přesný počet (inventura)":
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
                                f"Úprava stavu na {qty_val} ks (původně {cur_pocet} ks) – {sklad_id_to_name[target_sklad]}"
                            ])
                            clear_cache()
                            st.success(f"✅ Stav na skladu {sklad_id_to_name[target_sklad]} nastaven na {qty_val} ks!")
                            st.rerun()

        # Rozbalovací formulář pro ruční přidání nového produktu i pro běžné správce
        with st.expander("➕ Chybí produkt v katalogu e-shopu? Přidejte ho ručně"):
            with st.form("form_manual_product_all"):
                m_nazev = st.text_input("Název produktu *", placeholder="Např. Hořčice s medem")
                mc1, mc2 = st.columns(2)
                with mc1:
                    m_varianta = st.text_input("Gramáž / varianta", value="Standard", placeholder="Např. 200 g")
                    m_kategorie = st.text_input("Kategorie", value="Potraviny", placeholder="Např. Hořčice")
                with mc2:
                    m_cena = st.number_input("Cena za kus (Kč)", min_value=0.0, value=0.0, step=1.0)
                    m_kod = st.text_input("Kód produktu (volitelné)")
                if st.form_submit_button("Uložit nový produkt do katalogu"):
                    if m_nazev.strip():
                        new_pid = f"PRD-{str(uuid.uuid4())[:6].upper()}"
                        append_row_to_sheet("Katalog", [
                            new_pid, m_kod.strip(), m_nazev.strip(), m_varianta.strip() or "Standard",
                            m_kategorie.strip() or "Ostatní", m_cena, 0, "", ""
                        ])
                        clear_cache()
                        st.success(f"Produkt '{m_nazev}' byl přidán do katalogu!")
                        st.rerun()
                    else:
                        st.error("Vyplňte název produktu.")

        st.divider()
        st.markdown("#### 📋 Kompletní sortiment z e-shopu Nový Dvůr (co lze objednat)")
        ck1, ck2 = st.columns([2, 1])
        with ck1:
            kat_search = st.text_input("🔎 Hledat v sortimentu e-shopu:", placeholder="Název produktu, gramáž nebo kód...", key="kat_search_input")
        with ck2:
            kat_list = ["Všechny kategorie"] + sorted(df_katalog["kategorie"].dropna().unique().tolist())
            kat_sel = st.selectbox("Kategorie sortimentu:", kat_list, key="kat_sel_filter")

        df_kat_view = df_katalog.copy()
        if kat_search:
            ql = kat_search.lower()
            df_kat_view = df_kat_view[
                df_kat_view["nazev"].astype(str).str.lower().str.contains(ql) |
                df_kat_view["varianta_gramaz"].astype(str).str.lower().str.contains(ql) |
                df_kat_view["kod_produktu"].astype(str).str.lower().str.contains(ql)
            ]
        if kat_sel != "Všechny kategorie":
            df_kat_view = df_kat_view[df_kat_view["kategorie"] == kat_sel]

        st.write(f"Položek v katalogu e-shopu: **{len(df_kat_view)}**")
        st.dataframe(
            df_kat_view[["nazev", "varianta_gramaz", "kategorie", "cena", "kod_produktu", "url_zdroj"]].rename(columns={
                "nazev": "Název produktu",
                "varianta_gramaz": "Gramáž / Varianta",
                "kategorie": "Kategorie",
                "cena": "Cena na e-shopu (Kč)",
                "kod_produktu": "Kód",
                "url_zdroj": "Odkaz na e-shop"
            }),
            use_container_width=True,
            hide_index=True,
            column_config={"Odkaz na e-shop": st.column_config.LinkColumn("Odkaz na e-shop")}
        )

# ==============================================================================
# ZÁLOŽKA 3: 🛒 POPTAT ZBOŽÍ OD KOLEGY (E-MAIL PŘÍMO SPRÁVCI DANÉHO SKLADU)
# ==============================================================================
with tabs[2]:
    st.subheader("🛒 Poptat zboží od kolegy / správce skladu")
    st.write("Vyberte sklad, ze kterého si chcete zboží vzít. Správci daného skladu přijde upozornění přímo na e-mail.")
    
    if df_sklady.empty or df_katalog.empty:
        st.info("V systému zatím nejsou založené sklady nebo produkty.")
    else:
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

# ==============================================================================
# ZÁLOŽKA 4: 🔄 POPTÁVKY A HISTORIE (POTVRZENÍ PŘEDÁNÍ PRO OBĚ ROLE)
# ==============================================================================
with tabs[3]:
    st.subheader("🔄 Čekající poptávky mezi sklady")
    st.caption("Jakmile zboží předáte kolegovi, potvrďte zde předání – stavy na obou skladech se automaticky přepočítají.")

    if df_historie.empty:
        st.info("Zatím nebyly vytvořeny žádné poptávky ani pohyby.")
    else:
        ceka_df = df_historie[df_historie["stav"] == "CEKA"]
        if ceka_df.empty:
            st.success("✅ Žádné nevyřízené poptávky nečekají.")
        else:
            for idx, row in ceka_df.iterrows():
                zid = str(row["zaznam_id"])
                odkud = sklad_id_to_name.get(str(row["odkud_sklad_id"]), str(row["odkud_sklad_id"]))
                kam = sklad_id_to_name.get(str(row["kam_sklad_id"]), "Osobní odběr / výdej")
                p_name = prod_id_to_name.get(str(row["produkt_id"]), str(row["produkt_id"]))
                pocet = int(row["pocet"])

                with st.container(border=True):
                    c1, c2, c3 = st.columns([3, 1, 1])
                    with c1:
                        st.markdown(f"🚚 **POPTÁVKA ZBOŽÍ:** {p_name} — **{pocet} ks**")
                        st.write(f"Ze skladu: **{odkud}** ➡️ Kam: **{kam}**")
                        if row["poznamka"]:
                            st.caption(f"{row['poznamka']}")
                    with c2:
                        if st.button("✅ Potvrdit předání", key=f"app_{zid}", type="primary"):
                            update_stock(row["odkud_sklad_id"], row["produkt_id"], -pocet, set_exact=False)
                            if str(row["kam_sklad_id"]).strip():
                                update_stock(row["kam_sklad_id"], row["produkt_id"], pocet, set_exact=False)
                            sh = get_spreadsheet()
                            ws_h = sh.worksheet("Zadosti_a_Historie")
                            cell = ws_h.find(zid)
                            if cell:
                                ws_h.update_cell(cell.row, 4, "SCHVALENO")
                            clear_cache()
                            st.success("Předání potvrzeno a stavy skladů upraveny!")
                            st.rerun()
                    with c3:
                        if st.button("❌ Zrušit", key=f"rej_{zid}"):
                            sh = get_spreadsheet()
                            ws_h = sh.worksheet("Zadosti_a_Historie")
                            cell = ws_h.find(zid)
                            if cell:
                                ws_h.update_cell(cell.row, 4, "ZAMITNUTO")
                            clear_cache()
                            st.warning("Poptávka zrušena.")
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

# ==============================================================================
# ZÁLOŽKA 5 (POUZE ADMIN): ⚙️ SPRÁVA SKLADŮ A HROMADNÝ IMPORT Z WEBU
# ==============================================================================
if role == "admin":
    with tabs[4]:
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
