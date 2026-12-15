# -*- coding: utf-8 -*-
"""
Sdílený online skladový systém pro více poboček
Streamlit + Google Sheets (gspread)
"""
import hmac
import html
import unicodedata
import uuid
from datetime import datetime
from urllib.parse import quote, urljoin
from zoneinfo import ZoneInfo

import gspread
import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup

# ---------------------------------------------------------------------------
# NASTAVENÍ
# ---------------------------------------------------------------------------
st.set_page_config(page_title="Sdílený sklad", page_icon="📦", layout="wide")

SCHEMA = {
    "Sklady": ["sklad_id", "nazev", "spravce"],
    "Katalog": ["produkt_id", "nazev", "obrazek_url"],
    "Zasoby": ["sklad_id", "produkt_id", "pocet"],
    "Zadosti": [
        "zadost_id", "datum", "zadatel_sklad_id", "od_sklad_id",
        "produkt_id", "pocet", "stav", "datum_vyrizeni",
    ],
}
LAST_COL = {name: chr(ord("A") + len(cols) - 1) for name, cols in SCHEMA.items()}

STAV_CEKA, STAV_HOTOVO, STAV_ZRUSENO = "Čeká", "Vyřízeno", "Zrušeno"
GRID_COLS = 4

_PLACEHOLDER_SVG = (
    "<svg xmlns='http://www.w3.org/2000/svg' width='400' height='300'>"
    "<rect width='100%' height='100%' fill='#e9ecef'/>"
    "<text x='50%' y='50%' font-family='Arial' font-size='22' fill='#868e96' "
    "text-anchor='middle' dominant-baseline='middle'>Bez fotky</text></svg>"
)
PLACEHOLDER = "data:image/svg+xml;charset=utf-8," + quote(_PLACEHOLDER_SVG)

CSS = """
<style>
.block-container{padding-top:2rem;}
.pimg{width:100%;height:170px;object-fit:cover;border-radius:12px;background:#eef0f3;display:block;}
.pname{font-weight:600;line-height:1.3;margin:.6rem 0 .4rem 0;min-height:2.6em;
  display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;}
.badge{display:inline-block;padding:2px 12px;border-radius:999px;font-size:.85rem;
  font-weight:600;margin-bottom:.5rem;}
.b-ok{background:#e3f5e8;color:#17692f;}
.b-low{background:#fff1d6;color:#8a5200;}
.b-zero{background:#fde4e4;color:#a82525;}
.b-info{background:#e6eefc;color:#1f4fa3;}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# POMOCNÉ FUNKCE
# ---------------------------------------------------------------------------
def now_str() -> str:
    return datetime.now(ZoneInfo("Europe/Prague")).strftime("%d.%m.%Y %H:%M")


def new_id(prefix: str) -> str:
    # předpona s písmenem zabrání tomu, aby Google Tabulky ID převedly na číslo
    return f"{prefix}-{uuid.uuid4().hex[:8]}"


def norm(s) -> str:
    """Text bez diakritiky a malými písmeny (pro vyhledávání)."""
    s = unicodedata.normalize("NFD", str(s).lower())
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def image_html(url: str) -> str:
    url = (url or "").strip()
    if url.lower().startswith(("http://", "https://")):
        src = html.escape(url, quote=True)
    else:
        src = PLACEHOLDER
    return (
        f'<img class="pimg" src="{src}" alt="foto" loading="lazy" '
        f'referrerpolicy="no-referrer" '
        f'onerror="this.onerror=null;this.src=\'{PLACEHOLDER}\'">'
    )


def stock_badge(n: int) -> str:
    cls = "b-ok" if n >= 4 else ("b-low" if n >= 1 else "b-zero")
    return f'<span class="badge {cls}">{n} ks na skladu</span>'


def card_html(nazev: str, obrazek: str, badge: str = "") -> str:
    return (
        f'{image_html(obrazek)}'
        f'<div class="pname">{html.escape(str(nazev))}</div>{badge}'
    )


def grid(entries, render, ncols: int = GRID_COLS):
    """Vykreslí položky do mřížky o ncols sloupcích."""
    entries = list(entries)
    for i in range(0, len(entries), ncols):
        cols = st.columns(ncols)
        for col, entry in zip(cols, entries[i:i + ncols]):
            with col:
                render(entry)


# ---------------------------------------------------------------------------
# GOOGLE SHEETS
# ---------------------------------------------------------------------------
@st.cache_resource(show_spinner="Připojuji se ke Google Tabulce…")
def get_sheets() -> dict:
    """Připojí se ke tabulce a (když chybí) vytvoří listy se správnými hlavičkami."""
    gc = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    sh = gc.open_by_key(st.secrets["spreadsheet_id"])
    existing = {ws.title: ws for ws in sh.worksheets()}
    sheets = {}
    for name, cols in SCHEMA.items():
        ws = existing.get(name)
        if ws is None:
            ws = sh.add_worksheet(title=name, rows=1000, cols=len(cols))
        if not ws.row_values(1):
            ws.update(values=[cols], range_name="A1")
        sheets[name] = ws
    return sheets


@st.cache_data(ttl=30, show_spinner=False)
def load(name: str) -> pd.DataFrame:
    """Načte list jako DataFrame. Prázdný list = prázdný DataFrame se správnými sloupci."""
    cols = SCHEMA[name]
    values = get_sheets()[name].get_all_values()
    if len(values) <= 1:
        return pd.DataFrame(columns=cols).astype({c: "int64" if c == "pocet" else "object" for c in cols})
    header = [h.strip() for h in values[0]]
    rows = []
    for r in values[1:]:
        r = (r + [""] * len(header))[: len(header)]
        rows.append(r)
    df = pd.DataFrame(rows, columns=header)
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    df = df[cols].astype(str)
    df = df[df[cols[0]].str.strip() != ""]
    if "pocet" in df.columns:
        df["pocet"] = pd.to_numeric(df["pocet"], errors="coerce").fillna(0).astype(int)
    return df.reset_index(drop=True)


def touch():
    """Zneplatní cache a přinutí widgety, aby se načetly s novými hodnotami."""
    load.clear()
    st.session_state["ver"] = st.session_state.get("ver", 0) + 1


def append_row(name: str, row: dict):
    ws = get_sheets()[name]
    ws.append_row(
        [row.get(c, "") for c in SCHEMA[name]],
        value_input_option="RAW",
        table_range="A1",
    )
    touch()


def rewrite(name: str, df: pd.DataFrame):
    """Přepíše celý list (hlavička + data)."""
    ws = get_sheets()[name]
    cols = SCHEMA[name]
    data = [cols]
    for _, r in df.iterrows():
        data.append([int(r[c]) if c == "pocet" else str(r[c]) for c in cols])
    if len(data) > ws.row_count:
        ws.resize(rows=len(data) + 500)
    ws.update(values=data, range_name="A1", value_input_option="RAW")
    ws.batch_clear([f"A{len(data) + 1}:{LAST_COL[name]}"])
    touch()


# --- práce se zásobami ------------------------------------------------------
def stock(z: pd.DataFrame, sid: str, pid: str) -> int:
    m = (z.sklad_id == sid) & (z.produkt_id == pid)
    return int(z.loc[m, "pocet"].sum())


def set_stock(z: pd.DataFrame, sid: str, pid: str, qty: int) -> pd.DataFrame:
    qty = max(0, int(qty))
    m = (z.sklad_id == sid) & (z.produkt_id == pid)
    if m.any():
        z.loc[m, "pocet"] = qty
    elif qty > 0:
        z = pd.concat(
            [z, pd.DataFrame([{"sklad_id": sid, "produkt_id": pid, "pocet": qty}])],
            ignore_index=True,
        )
    z["pocet"] = pd.to_numeric(z["pocet"]).astype(int)
    return z[z.pocet > 0].reset_index(drop=True)


def cancel_requests(mask_fn):
    zad = load("Zadosti")
    if zad.empty:
        return
    m = mask_fn(zad) & (zad.stav == STAV_CEKA)
    if m.any():
        zad.loc[m, "stav"] = STAV_ZRUSENO
        zad.loc[m, "datum_vyrizeni"] = now_str()
        rewrite("Zadosti", zad)


def confirm_transfer(zid: str, add_to_requester: bool):
    """Vrátí None při úspěchu, jinak text chyby."""
    touch()  # čerstvá data
    zad, z = load("Zadosti"), load("Zasoby")
    m = zad.zadost_id == zid
    if not m.any():
        return "Žádost nebyla nalezena."
    r = zad[m].iloc[0]
    if r["stav"] != STAV_CEKA:
        return "Tato žádost už byla vyřízena nebo zrušena."
    pocet = int(r["pocet"])
    have = stock(z, r["od_sklad_id"], r["produkt_id"])
    if have < pocet:
        return f"Na zdrojovém skladu je jen {have} ks, žádost chce {pocet} ks."
    z = set_stock(z, r["od_sklad_id"], r["produkt_id"], have - pocet)
    if add_to_requester:
        cur = stock(z, r["zadatel_sklad_id"], r["produkt_id"])
        z = set_stock(z, r["zadatel_sklad_id"], r["produkt_id"], cur + pocet)
    rewrite("Zasoby", z)
    zad.loc[m, "stav"] = STAV_HOTOVO
    zad.loc[m, "datum_vyrizeni"] = now_str()
    rewrite("Zadosti", zad)
    return None


# ---------------------------------------------------------------------------
# IMPORT Z WEBU DODAVATELE
# ---------------------------------------------------------------------------
def _meta(soup: BeautifulSoup, *keys) -> str:
    for k in keys:
        tag = soup.find("meta", attrs={"property": k}) or soup.find("meta", attrs={"name": k})
        if tag and str(tag.get("content", "")).strip():
            return str(tag["content"]).strip()
    return ""


def scrape_product(url: str) -> dict:
    """Pokusí se z URL vytáhnout název a hlavní obrázek. Nikdy nevyhodí výjimku."""
    out = {"nazev": "", "obrazek": "", "error": ""}
    url = (url or "").strip()
    if not url:
        out["error"] = "Zadejte adresu produktu."
        return out
    if not url.lower().startswith(("http://", "https://")):
        url = "https://" + url
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
        ),
        "Accept-Language": "cs,en;q=0.8",
    }
    try:
        r = requests.get(url, headers=headers, timeout=10)
        r.raise_for_status()
    except requests.exceptions.Timeout:
        out["error"] = "Web neodpověděl včas. Zkuste to znovu, nebo údaje zadejte ručně."
        return out
    except requests.exceptions.HTTPError as e:
        code = e.response.status_code if e.response is not None else "?"
        out["error"] = (
            f"Web vrátil chybu {code} (možná blokuje automatické stahování). "
            "Údaje zadejte ručně."
        )
        return out
    except requests.exceptions.RequestException:
        out["error"] = "Stránku se nepodařilo načíst. Zkontrolujte adresu, nebo údaje zadejte ručně."
        return out

    try:
        soup = BeautifulSoup(r.content, "html.parser")
        nazev = _meta(soup, "og:title", "twitter:title")
        if not nazev:
            h1 = soup.find("h1")
            if h1:
                nazev = h1.get_text(" ", strip=True)
        if not nazev and soup.title and soup.title.string:
            nazev = soup.title.string
        out["nazev"] = " ".join(nazev.split())

        img = _meta(soup, "og:image", "og:image:secure_url", "twitter:image", "twitter:image:src")
        if not img:
            link = soup.find("link", rel="image_src")
            if link and link.get("href"):
                img = str(link["href"]).strip()
        if img:
            out["obrazek"] = urljoin(r.url, img)
    except Exception:
        out["error"] = "Stránku se nepodařilo zpracovat. Údaje zadejte ručně."
        return out

    if not out["nazev"] and not out["obrazek"]:
        out["error"] = "Na stránce se nepodařilo najít název ani obrázek. Zadejte je ručně."
    return out


def do_import():
    """Callback tlačítka 'Načíst z webu'."""
    res = scrape_product(st.session_state.get("imp_url", ""))
    if res["nazev"]:
        st.session_state["new_nazev"] = res["nazev"]
    if res["obrazek"]:
        st.session_state["new_img"] = res["obrazek"]
    if res["error"]:
        st.session_state["cat_msg"] = ("error", res["error"])
    elif not res["obrazek"]:
        st.session_state["cat_msg"] = ("warning", "Název načten, ale obrázek se nepodařilo najít. Vložte jeho URL ručně.")
    elif not res["nazev"]:
        st.session_state["cat_msg"] = ("warning", "Obrázek načten, ale název se nepodařilo najít. Doplňte ho ručně.")
    else:
        st.session_state["cat_msg"] = ("success", "Načteno. Zkontrolujte údaje níže a uložte je do katalogu.")


def save_product():
    """Callback tlačítka 'Uložit do katalogu'."""
    nazev = st.session_state.get("new_nazev", "").strip()
    img = st.session_state.get("new_img", "").strip()
    if not nazev:
        st.session_state["cat_msg"] = ("error", "Vyplňte název produktu.")
        return
    if img and not img.lower().startswith(("http://", "https://")):
        st.session_state["cat_msg"] = ("error", "Odkaz na obrázek musí začínat http:// nebo https://")
        return
    kat = load("Katalog")
    if (kat.nazev.map(norm) == norm(nazev)).any():
        st.session_state["cat_msg"] = ("error", "Produkt se stejným názvem už v katalogu je.")
        return
    try:
        append_row("Katalog", {"produkt_id": new_id("P"), "nazev": nazev, "obrazek_url": img})
    except Exception as e:  # noqa: BLE001
        st.session_state["cat_msg"] = ("error", f"Uložení se nepovedlo: {e}")
        return
    st.session_state["new_nazev"] = ""
    st.session_state["new_img"] = ""
    st.session_state["imp_url"] = ""
    st.session_state["cat_msg"] = None
    st.session_state["flash"] = f"Produkt „{nazev}“ byl přidán do katalogu."


# ---------------------------------------------------------------------------
# PŘIHLÁŠENÍ (volitelné) A PŘIPOJENÍ
# ---------------------------------------------------------------------------
def check_password() -> bool:
    pw = st.secrets.get("app_password", "")
    if not pw or st.session_state.get("auth"):
        return True
    st.title("📦 Sdílený sklad")
    with st.form("login"):
        entered = st.text_input("Heslo", type="password")
        ok = st.form_submit_button("Přihlásit", type="primary")
    if ok:
        if hmac.compare_digest(entered.encode(), str(pw).encode()):
            st.session_state["auth"] = True
            st.rerun()
        else:
            st.error("Nesprávné heslo.")
    return False


def connect_or_stop():
    try:
        get_sheets()
    except KeyError as e:
        st.error(
            f"Chybí nastavení v Secrets: {e}. "
            "Projděte si prosím návod (krok s Secrets) – potřebujete `spreadsheet_id` a `[gcp_service_account]`."
        )
        st.stop()
    except gspread.exceptions.SpreadsheetNotFound:
        st.error(
            "Tabulka nebyla nalezena. Zkontrolujte `spreadsheet_id` a ověřte, že je tabulka "
            "nasdílená na e-mail servisního účtu (role Editor)."
        )
        st.stop()
    except gspread.exceptions.APIError as e:
        st.error(f"Google API vrátilo chybu: {e}. Zkontrolujte, že je zapnuté Google Sheets API.")
        st.stop()
    except Exception as e:  # noqa: BLE001
        st.error(f"Nepodařilo se připojit ke Google Tabulce: {e}")
        st.stop()


# ---------------------------------------------------------------------------
# DIALOG: POŽÁDAT / ZAMLUVIT
# ---------------------------------------------------------------------------
@st.dialog("📩 Požádat / Zamluvit")
def request_dialog(produkt_id: str, od_id: str):
    sklady, katalog, zasoby = load("Sklady"), load("Katalog"), load("Zasoby")
    prod = katalog[katalog.produkt_id == produkt_id]
    od = sklady[sklady.sklad_id == od_id]
    if prod.empty or od.empty:
        st.error("Produkt nebo sklad už neexistuje. Obnovte stránku.")
        return
    p, o = prod.iloc[0], od.iloc[0]
    available = stock(zasoby, od_id, produkt_id)

    st.markdown(card_html(p["nazev"], p["obrazek_url"], stock_badge(available)), unsafe_allow_html=True)
    st.write(f"Žádáte o produkt ze skladu **{o['nazev']}** (správce: {o['spravce']}).")

    others = sklady[sklady.sklad_id != od_id]
    if others.empty:
        st.info("K podání žádosti potřebujete alespoň dva sklady.")
        return
    if available < 1:
        st.warning("Na tomto skladu už produkt není.")
        return

    names = dict(zip(others.sklad_id, others.nazev))
    with st.form("req_form"):
        zad = st.selectbox("Kdo žádá (váš sklad)", options=list(names), format_func=lambda i: names[i])
        pocet = st.number_input("Počet kusů", min_value=1, max_value=available, value=1, step=1)
        ok = st.form_submit_button("Odeslat žádost", type="primary", use_container_width=True)
    if ok:
        try:
            append_row("Zadosti", {
                "zadost_id": new_id("Z"), "datum": now_str(),
                "zadatel_sklad_id": zad, "od_sklad_id": od_id,
                "produkt_id": produkt_id, "pocet": int(pocet),
                "stav": STAV_CEKA, "datum_vyrizeni": "",
            })
        except Exception as e:  # noqa: BLE001
            st.error(f"Žádost se nepodařilo uložit: {e}")
            return
        st.session_state["flash"] = "Žádost byla odeslána. Najdete ji v záložce Žádosti o přesun."
        st.rerun()


# ---------------------------------------------------------------------------
# ZÁLOŽKA 1: PŘEHLED SKLADŮ
# ---------------------------------------------------------------------------
def tab_overview(sklady, katalog, zasoby, zadosti):
    pending = int((zadosti.stav == STAV_CEKA).sum()) if not zadosti.empty else 0
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Sklady", len(sklady))
    m2.metric("Produkty v katalogu", len(katalog))
    m3.metric("Kusů celkem", int(zasoby.pocet.sum()) if not zasoby.empty else 0)
    m4.metric("Čekající žádosti", pending)

    q = st.text_input("🔍 Rychlé vyhledávání produktu", placeholder="Začněte psát název produktu…", key="q")
    qn = norm(q.strip())

    if sklady.empty:
        st.info("Zatím nejsou vytvořené žádné sklady. Přidáte je v záložce **Katalog a správa skladů**.")
        return
    if katalog.empty:
        st.info("Katalog je zatím prázdný. Produkty přidáte v záložce **Katalog a správa skladů**.")
        return

    prod = katalog.drop_duplicates("produkt_id").set_index("produkt_id")
    shown = 0
    for _, s in sklady.iterrows():
        items = zasoby[(zasoby.sklad_id == s["sklad_id"]) & (zasoby.pocet > 0) & zasoby.produkt_id.isin(prod.index)]
        if qn:
            items = items[items.produkt_id.map(lambda pid: qn in norm(prod.at[pid, "nazev"]))]
            if items.empty:
                continue
        shown += 1
        items = items.assign(_n=items.produkt_id.map(lambda pid: norm(prod.at[pid, "nazev"]))).sort_values("_n")
        label = f"🏬 {s['nazev']}  ·  správce: {s['spravce']}  ·  {len(items)} produktů / {int(items.pocet.sum())} ks"
        with st.expander(label, expanded=bool(qn)):
            if items.empty:
                st.caption("Na tomto skladu zatím nic není.")
                continue

            def render(row, sid=s["sklad_id"]):
                pid, n = row["produkt_id"], int(row["pocet"])
                with st.container(border=True):
                    st.markdown(
                        card_html(prod.at[pid, "nazev"], prod.at[pid, "obrazek_url"], stock_badge(n)),
                        unsafe_allow_html=True,
                    )
                    if st.button("📩 Požádat / Zamluvit", key=f"req_{sid}_{pid}", use_container_width=True):
                        request_dialog(pid, sid)

            grid([r for _, r in items.iterrows()], render)

    if qn and shown == 0:
        st.warning(f"Pro „{q}“ nebyl na žádném skladu nalezen žádný produkt.")


# ---------------------------------------------------------------------------
# ZÁLOŽKA 2: ŽÁDOSTI O PŘESUN
# ---------------------------------------------------------------------------
def tab_requests(sklady, katalog, zasoby, zadosti):
    snames = dict(zip(sklady.sklad_id, sklady.nazev))
    pnames = dict(zip(katalog.produkt_id, katalog.nazev))

    c1, c2 = st.columns([2, 3], vertical_alignment="center")
    filt = c1.radio("Zobrazit", [STAV_CEKA, STAV_HOTOVO, STAV_ZRUSENO, "Vše"], horizontal=True, key="req_filter")
    add_req = c2.checkbox("Po potvrzení přičíst kusy i na sklad žadatele", value=True, key="req_add")

    if zadosti.empty:
        st.info("Zatím nebyly odeslány žádné žádosti.")
        return
    df = zadosti if filt == "Vše" else zadosti[zadosti.stav == filt]
    df = df.iloc[::-1]  # nejnovější nahoře
    if df.empty:
        st.info(f"Žádné žádosti ve stavu „{filt}“.")
        return

    for _, z in df.iterrows():
        zid = z["zadost_id"]
        with st.container(border=True):
            a, b, c = st.columns([5, 2, 3], vertical_alignment="center")
            a.markdown(f"**{pnames.get(z['produkt_id'], '(smazaný produkt)')}** · {int(z['pocet'])} ks")
            a.caption(
                f"🧑 Žádá: **{snames.get(z['zadatel_sklad_id'], '(smazaný sklad)')}**  →  "
                f"od: **{snames.get(z['od_sklad_id'], '(smazaný sklad)')}**  ·  odesláno {z['datum']}"
            )
            cls = {"Čeká": "b-low", "Vyřízeno": "b-ok", "Zrušeno": "b-zero"}.get(z["stav"], "b-info")
            extra = f" ({z['datum_vyrizeni']})" if z["datum_vyrizeni"] else ""
            b.markdown(f'<span class="badge {cls}">{html.escape(z["stav"])}</span>{html.escape(extra)}', unsafe_allow_html=True)
            if z["stav"] == STAV_CEKA:
                ok_col, no_col = c.columns(2)
                if ok_col.button("✅ Potvrdit předání", key=f"ok_{zid}", type="primary", use_container_width=True):
                    try:
                        err = confirm_transfer(zid, add_req)
                    except Exception as e:  # noqa: BLE001
                        err = f"Chyba při zápisu: {e}"
                    if err:
                        st.error(err)
                    else:
                        st.session_state["flash"] = "Předání potvrzeno, stavy skladů byly upraveny."
                        st.rerun()
                if no_col.button("✖ Zrušit", key=f"no_{zid}", use_container_width=True):
                    try:
                        cancel_requests(lambda d, zid=zid: d.zadost_id == zid)
                        st.session_state["flash"] = "Žádost byla zrušena."
                        st.rerun()
                    except Exception as e:  # noqa: BLE001
                        st.error(f"Chyba při zápisu: {e}")


# ---------------------------------------------------------------------------
# ZÁLOŽKA 3: PŘIDAT ZBOŽÍ NA SKLAD
# ---------------------------------------------------------------------------
def tab_add_stock(sklady, katalog, zasoby):
    if sklady.empty:
        st.info("Nejdřív vytvořte alespoň jeden sklad v záložce **Katalog a správa skladů**.")
        return
    names = dict(zip(sklady.sklad_id, sklady.nazev))
    spr = dict(zip(sklady.sklad_id, sklady.spravce))
    sid = st.selectbox(
        "Vyberte svůj sklad",
        options=list(names),
        format_func=lambda i: f"{names[i]}  (správce: {spr[i]})",
        key="add_sklad",
    )
    my = zasoby[zasoby.sklad_id == sid]
    st.caption(f"Na tomto skladu je {len(my)} druhů produktů, celkem {int(my.pocet.sum()) if not my.empty else 0} ks.")

    if katalog.empty:
        st.info("Společný katalog je zatím prázdný. Produkty do něj přidáte v záložce **Katalog a správa skladů**.")
        return

    open_now = st.session_state.get("picker_sklad") == sid
    if not open_now:
        if st.button("➕ Přidat produkty na můj sklad", type="primary"):
            st.session_state["picker_sklad"] = sid
            st.rerun()
        return

    if st.button("✖ Zavřít výběr"):
        st.session_state["picker_sklad"] = None
        st.rerun()

    st.divider()
    f1, f2 = st.columns([3, 2], vertical_alignment="bottom")
    q = f1.text_input("🔍 Hledat v katalogu", key="picker_q")
    only = f2.checkbox("Jen produkty, které už na skladu mám", key="picker_only")

    cur = dict(zip(my.produkt_id, my.pocet))
    cat = katalog.copy()
    if q.strip():
        cat = cat[cat.nazev.map(lambda n: norm(q.strip()) in norm(n))]
    if only:
        cat = cat[cat.produkt_id.isin(cur.keys())]
    cat = cat.assign(_n=cat.nazev.map(norm)).sort_values("_n")
    if cat.empty:
        st.warning("Nic nenalezeno.")
        return

    ver = st.session_state.get("ver", 0)
    values = {}
    hledat = st.text_input("🔍 Hledat produkt:", "")   # <--- PŘIDEJTE SEM (nad with st.form)
    if hledat:                                         # <--- A SEM
        cat = cat[cat["nazev"].str.contains(hledat, case=False, na=False)]
    with st.form(f"picker_form_{sid}"):
        st.caption("U produktů, které máte na skladu, zadejte počet kusů (0 = produkt na skladu nemáte). Potom uložte.")

        def render(row):
            pid = row["produkt_id"]
            with st.container(border=True):
                st.markdown(card_html(row["nazev"], row["obrazek_url"]), unsafe_allow_html=True)
                st.write(row['ceny'])
                values[pid] = st.number_input(
                    "Kusů na skladu", min_value=0, step=1, value=int(cur.get(pid, 0)),
                    key=f"qty_{ver}_{sid}_{pid}",
                )
 
        grid([r for _, r in cat.iterrows()], render)
        saved = st.form_submit_button("💾 Uložit stav skladu", type="primary", use_container_width=True)

    if saved:
        try:
            z = load("Zasoby")
            changed = 0
            for pid, val in values.items():
                if int(val) != int(cur.get(pid, 0)):
                    z = set_stock(z, sid, pid, int(val))
                    changed += 1
            if changed:
                rewrite("Zasoby", z)
                st.session_state["flash"] = f"Uloženo ({changed} změn)."
            else:
                st.session_state["flash"] = "Žádné změny k uložení."
            st.rerun()
        except Exception as e:  # noqa: BLE001
            st.error(f"Uložení se nepovedlo: {e}")


# ---------------------------------------------------------------------------
# ZÁLOŽKA 4: KATALOG A SPRÁVA SKLADŮ
# ---------------------------------------------------------------------------
def delete_sklad(sid: str):
    s = load("Sklady")
    rewrite("Sklady", s[s.sklad_id != sid])
    z = load("Zasoby")
    rewrite("Zasoby", z[z.sklad_id != sid])
    cancel_requests(lambda d: (d.zadatel_sklad_id == sid) | (d.od_sklad_id == sid))


def delete_product(pid: str):
    k = load("Katalog")
    rewrite("Katalog", k[k.produkt_id != pid])
    z = load("Zasoby")
    rewrite("Zasoby", z[z.produkt_id != pid])
    cancel_requests(lambda d: d.produkt_id == pid)


def tab_admin(sklady, katalog, zasoby):
    ver = st.session_state.get("ver", 0)

    # ---------------- SKLADY ----------------
    st.subheader("🏬 Správa skladů")
    with st.form("new_sklad", clear_on_submit=True):
        c1, c2, c3 = st.columns([3, 3, 2], vertical_alignment="bottom")
        n = c1.text_input("Název skladu")
        sp = c2.text_input("Jméno správce")
        add = c3.form_submit_button("➕ Vytvořit sklad", type="primary", use_container_width=True)
    if add:
        if not n.strip() or not sp.strip():
            st.error("Vyplňte název skladu i jméno správce.")
        elif (sklady.nazev.map(norm) == norm(n.strip())).any():
            st.error("Sklad se stejným názvem už existuje.")
        else:
            try:
                append_row("Sklady", {"sklad_id": new_id("S"), "nazev": n.strip(), "spravce": sp.strip()})
                st.session_state["flash"] = f"Sklad „{n.strip()}“ byl vytvořen."
                st.rerun()
            except Exception as e:  # noqa: BLE001
                st.error(f"Uložení se nepovedlo: {e}")

    if sklady.empty:
        st.caption("Zatím žádné sklady.")
    for _, s in sklady.iterrows():
        a, b, c = st.columns([4, 3, 2], vertical_alignment="center")
        a.markdown(f"**{s['nazev']}**")
        b.write(f"Správce: {s['spravce']}")
        with c.popover("🗑️ Smazat", use_container_width=True):
            st.warning("Smaže sklad i všechny jeho zásoby a zruší čekající žádosti s ním spojené.")
            if st.button("Ano, smazat sklad", key=f"delS_{ver}_{s['sklad_id']}", type="primary"):
                try:
                    delete_sklad(s["sklad_id"])
                    st.session_state["flash"] = f"Sklad „{s['nazev']}“ byl smazán."
                    st.rerun()
                except Exception as e:  # noqa: BLE001
                    st.error(f"Smazání se nepovedlo: {e}")

    st.divider()

    # ---------------- KATALOG ----------------
    st.subheader("🗂️ Hlavní katalog produktů")
    st.markdown("**Přidat produkt**")
    st.text_input(
        "🌐 Chytrý import: vložte adresu (URL) produktu z webu dodavatele",
        key="imp_url", placeholder="https://www.dodavatel.cz/produkt/…",
    )
    st.button("🔎 Načíst název a obrázek z webu", on_click=do_import)

    msg = st.session_state.get("cat_msg")
    if msg:
        getattr(st, msg[0])(msg[1])

    st.text_input("Název produktu", key="new_nazev")
    st.text_input("Odkaz na obrázek (URL)", key="new_img", placeholder="https://…/foto.jpg")
    prev_url = st.session_state.get("new_img", "").strip()
    if prev_url.lower().startswith(("http://", "https://")):
        st.caption("Náhled obrázku:")
        st.markdown(image_html(prev_url), unsafe_allow_html=True)
    st.button("💾 Uložit do katalogu", type="primary", on_click=save_product)

    st.markdown("&nbsp;")
    st.markdown(f"**Produkty v katalogu ({len(katalog)})**")
    if katalog.empty:
        st.caption("Katalog je zatím prázdný.")
        return
    totals = zasoby.groupby("produkt_id")["pocet"].sum().to_dict() if not zasoby.empty else {}
    cat = katalog.assign(_n=katalog.nazev.map(norm)).sort_values("_n")

    def render(row):
        pid = row["produkt_id"]
        with st.container(border=True):
            st.markdown(
                card_html(row["nazev"], row["obrazek_url"],
                          f'<span class="badge b-info">{int(totals.get(pid, 0))} ks celkem</span>'),
                unsafe_allow_html=True,
            )
            e, d = st.columns(2)
            with e.popover("✏️ Upravit", use_container_width=True):
                nn = st.text_input("Název", value=row["nazev"], key=f"en_{ver}_{pid}")
                ni = st.text_input("URL obrázku", value=row["obrazek_url"], key=f"ei_{ver}_{pid}")
                if st.button("Uložit změny", key=f"es_{ver}_{pid}", type="primary"):
                    if not nn.strip():
                        st.error("Název nesmí být prázdný.")
                    elif ni.strip() and not ni.strip().lower().startswith(("http://", "https://")):
                        st.error("URL musí začínat http:// nebo https://")
                    else:
                        try:
                            k = load("Katalog")
                            k.loc[k.produkt_id == pid, ["nazev", "obrazek_url"]] = [nn.strip(), ni.strip()]
                            rewrite("Katalog", k)
                            st.session_state["flash"] = "Produkt upraven."
                            st.rerun()
                        except Exception as ex:  # noqa: BLE001
                            st.error(f"Uložení se nepovedlo: {ex}")
            with d.popover("🗑️ Smazat", use_container_width=True):
                st.warning("Produkt zmizí z katalogu i ze všech skladů.")
                if st.button("Ano, smazat", key=f"dp_{ver}_{pid}", type="primary"):
                    try:
                        delete_product(pid)
                        st.session_state["flash"] = f"Produkt „{row['nazev']}“ byl smazán."
                        st.rerun()
                    except Exception as ex:  # noqa: BLE001
                        st.error(f"Smazání se nepovedlo: {ex}")

    grid([r for _, r in cat.iterrows()], render)


# ---------------------------------------------------------------------------
# HLAVNÍ PROGRAM
# ---------------------------------------------------------------------------
def main():
    if not check_password():
        st.stop()
    connect_or_stop()

    if "flash" in st.session_state:
        st.toast(st.session_state.pop("flash"), icon="✅")

    h1, h2 = st.columns([6, 1], vertical_alignment="center")
    h1.title("📦 Sdílený sklad")
    if h2.button("🔄 Obnovit", use_container_width=True):
        touch()
        st.rerun()

    try:
        sklady, katalog, zasoby, zadosti = (load(n) for n in ("Sklady", "Katalog", "Zasoby", "Zadosti"))
    except gspread.exceptions.APIError as e:
        st.error(
            "Google dočasně omezil počet dotazů (nebo nastala jiná chyba API). "
            f"Počkejte minutu a stiskněte „Obnovit“. Detail: {e}"
        )
        st.stop()
    except Exception as e:  # noqa: BLE001
        st.error(f"Data se nepodařilo načíst: {e}")
        st.stop()

    pending = int((zadosti.stav == STAV_CEKA).sum()) if not zadosti.empty else 0
    t1, t2, t3, t4 = st.tabs([
        "🏬 Přehled skladů",
        f"🔁 Žádosti o přesun ({pending})",
        "➕ Přidat zboží na sklad",
        "🗂️ Katalog a správa skladů",
    ])
    with t1:
        tab_overview(sklady, katalog, zasoby, zadosti)
    with t2:
        tab_requests(sklady, katalog, zasoby, zadosti)
    with t3:
        tab_add_stock(sklady, katalog, zasoby)
    with t4:
        tab_admin(sklady, katalog, zasoby)


main()
