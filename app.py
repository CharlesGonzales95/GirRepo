# -*- coding: utf-8 -*-
import io
import json
import re
import sqlite3
import zipfile

import pandas as pd

from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


DB_PATH = "prices.db"

# ======================================================================
# 1. База данных прайс-листа
# ======================================================================

def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_conn() as conn:
        conn.execute(
            "CREATE TABLE IF NOT EXISTS prices ("
            " id INTEGER PRIMARY KEY AUTOINCREMENT,"
            " name TEXT NOT NULL,"
            " article TEXT DEFAULT '',"
            " price REAL DEFAULT 0,"
            " unit TEXT DEFAULT '',"
            " category TEXT DEFAULT '')"
        )
        conn.execute("CREATE INDEX IF NOT EXISTS idx_prices_name ON prices(name)")


def clear_db():
    with get_conn() as conn:
        conn.execute("DELETE FROM prices")


def db_count():
    with get_conn() as conn:
        return conn.execute("SELECT COUNT(*) FROM prices").fetchone()[0]

def db_stats():
    conn = get_conn()
    total = conn.execute("SELECT COUNT(*) FROM prices").fetchone()[0]
    with_price = conn.execute("SELECT COUNT(*) FROM prices WHERE price > 0").fetchone()[0]
    conn.close()
    return total, with_price

def add_items(items):
    """Добавляет позиции, пропуская полные дубликаты. Возвращает число добавленных."""
    if not items:
        return 0
    added = 0
    with get_conn() as conn:
        existing = {
            (r["name"], r["article"] or "", round(r["price"], 2))
            for r in conn.execute("SELECT name, article, price FROM prices")
        }
        cur = conn.cursor()
        for it in items:
            key = (it["name"], it.get("article") or "", round(it["price"], 2))
            if key in existing:
                continue
            cur.execute(
                "INSERT INTO prices (name, article, price, unit, category) VALUES (?,?,?,?,?)",
                (it["name"], it.get("article") or "", it["price"],
                 it.get("unit") or "", it.get("category") or ""),
            )
            existing.add(key)
            added += 1
    return added

def get_all_prices():
    conn = get_conn()
    rows = conn.execute(
        "SELECT name, article, category, price FROM prices ORDER BY category, name"
    ).fetchall()
    conn.close()
    return [{"Наименование": r[0], "Артикул": r[1], "Категория": r[2], "Цена": r[3]} for r in rows]

def restore_db(items):
    """Полностью перезаписывает базу (используется при загрузке ZIP-проекта)."""
    with get_conn() as conn:
        conn.execute("DELETE FROM prices")
        conn.executemany(
            "INSERT INTO prices (name, article, price, unit, category) VALUES (?,?,?,?,?)",
            [
                (it.get("name") or "", it.get("article") or "", float(it.get("price") or 0),
                 it.get("unit") or "", it.get("category") or "")
                for it in items
            ],
        )


def _escape_like(q):
    return q.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")


def find_options(query, limit=8):
    """Поиск позиций по подстроке в названии или артикуле."""
    q = query.strip()
    if not q:
        return []
    like = "%" + _escape_like(q) + "%"
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT name, article, price, category FROM prices "
            "WHERE name LIKE ? ESCAPE '\\' OR article LIKE ? ESCAPE '\\' "
            "ORDER BY name LIMIT ?",
            (like, like, limit * 10),
        ).fetchall()
    return [dict(r) for r in rows[:limit]]


# ======================================================================
# 2. Разбор прайс-листа Excel
# ======================================================================

def _clean_cell(df, row, col):
    if col is None or col >= df.shape[1]:
        return ""
    v = df.iloc[row, col]
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v).strip()


def parse_price(v):
    """Разбирает цену: числа, строки '1,414.00', '176,00 руб.' и т.п."""
    if v is None or (isinstance(v, float) and pd.isna(v)) or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("\xa0", "").replace(" ", "")
    s = re.sub(r"(?i)(руб\.?|rub|₽|р\.)$", "", s).strip()
    if not s or not re.search(r"\d", s):
        return None
    if re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")          # '1,414.00' -> 1414.00
    else:
        s = s.replace(",", ".")         # '176,50' -> 176.50
    try:
        return float(s)
    except ValueError:
        return None


def import_price_from_excel(xlsx_bytes):
    """Разбирает прайс-лист. Возвращает (список позиций, список категорий).

    Заголовок ищется по колонкам «Артикул», «Наименование», «Прайс-лист»
    (или «Цена»/«Стоимость»). Строки с заполненным «Артикул» и пустым
    «Наименование» считаются названиями категорий.
    """
    raw = pd.read_excel(io.BytesIO(xlsx_bytes), header=None, dtype=object)

    col_article = col_name = col_price = None
    start = 0
    for i in range(min(len(raw), 30)):
        cells = [_clean_cell(raw, i, j).casefold() for j in range(raw.shape[1])]
        if not any("наименован" in c or c in ("товар", "название", "описание") for c in cells):
            continue
        for j, c in enumerate(cells):
            if col_article is None and (
                    "артикул" in c or c in ("арт.", "арт", "код", "код товара", "номер", "sku")
            ):
                col_article = j
            elif col_name is None and ("наименован" in c or c in ("товар", "название", "описание")):
                col_name = j
            elif col_price is None and (c in ("цена", "стоимость") or "прайс" in c or c.startswith("цена")):
                col_price = j
        if col_name is not None and col_price is not None:
            start = i + 1
            break

    if col_name is None or col_price is None:
        # Заголовок не найден — эвристика: артикул, наименование, последняя колонка — цена.
        col_article, col_name = 0, 1
        col_price = raw.shape[1] - 1

    items, categories = [], []
    for i in range(start, len(raw)):
        article = _clean_cell(raw, i, col_article)
        name = _clean_cell(raw, i, col_name)
        price = parse_price(raw.iloc[i, col_price]) if col_price < raw.shape[1] else None
        if article and not name:
            categories.append(article)
            continue
        if not name or price is None:
            continue
        items.append({
            "name": name,
            "article": article,
            "price": price,
            "unit": "",
            "category": categories[-1] if categories else "",
        })
    return items, categories


# ======================================================================
# 3. Проект: сохранение и загрузка в ZIP
# ======================================================================

def pack_project_zip(meta, materials, works):
    """ZIP с project.json (смета) и prices.json (снимок базы прайса)."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("project.json", json.dumps(
            {"meta": meta, "materials": materials, "works": works},
            ensure_ascii=False, indent=2))
        z.writestr("prices.json", json.dumps(get_all_prices(), ensure_ascii=False))
    return buf.getvalue()


def unpack_project_zip(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        proj = json.loads(z.read("project.json").decode("utf-8"))
        prices = json.loads(z.read("prices.json").decode("utf-8"))
    return proj, prices


# ---------- Экспорт сметы в Excel ----------
def build_estimate_xlsx(meta, materials, works):
    wb = Workbook()
    ws = wb.active
    ws.title = "Смета"
    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    f_bold = Font(bold=True)
    f_head = Font(bold=True, color="FFFFFF")
    f_title = Font(bold=True, size=14)
    fill_head = PatternFill("solid", fgColor="2F5496")
    fill_mat = PatternFill("solid", fgColor="D9E1F2")
    fill_work = PatternFill("solid", fgColor="FCE4D6")
    fill_grand = PatternFill("solid", fgColor="C6E0B4")
    wrap = Alignment(wrap_text=True, vertical="center")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    headers = ["№", "Наименование", "Артикул", "Кол-во", "Цена за ед.", "Итого"]
    widths = [5, 46, 16, 9, 13, 15]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1
    c = ws.cell(r, 1, "Смета: " + str(meta.get("name") or ""))
    c.font = f_title
    r += 1
    if meta.get("client"):
        ws.cell(r, 1, "Клиент: " + str(meta["client"]))
        r += 1
    ws.cell(r, 1, "Дата: " + datetime.now().strftime("%d.%m.%Y"))
    r += 2

    def block(start, title, rows, fill):
        rr = start
        ws.cell(rr, 1, title).font = Font(bold=True, size=12)
        rr += 1
        for j, h in enumerate(headers, 1):
            cell = ws.cell(rr, j, h)
            cell.font = f_head
            cell.fill = fill_head
            cell.border = border
            cell.alignment = center
        rr += 1
        total = 0.0
        for n, it in enumerate(rows, 1):
            name, article, qty, price, itog = _row_fields(it)
            total += itog
            vals = [n, name, article, qty, price, itog]
            for j, v in enumerate(vals, 1):
                cell = ws.cell(rr, j, v)
                cell.border = border
                if j >= 4:
                    cell.number_format = "#,##0.00"
                if j == 2:
                    cell.alignment = wrap
            rr += 1
        for j in range(1, 6):
            ws.cell(rr, j).fill = fill
            ws.cell(rr, j).border = border
        c = ws.cell(rr, 5, "Итого:")
        c.font = f_bold
        c.alignment = Alignment(horizontal="right")
        c = ws.cell(rr, 6, total)
        c.font = f_bold
        c.number_format = "#,##0.00"
        c.border = border
        c.fill = fill
        return rr + 2, total

    r, mat_total = block(r, "МАТЕРИАЛЫ", materials, fill_mat)
    r, work_total = block(r, "РАБОТЫ", works, fill_work)
    c = ws.cell(r, 5, "ОБЩИЙ БЮДЖЕТ:")
    c.font = Font(bold=True, size=12)
    c.alignment = Alignment(horizontal="right")
    c = ws.cell(r, 6, round(mat_total + work_total, 2))
    c.font = Font(bold=True, size=12)
    c.number_format = "#,##0.00"
    for j in (5, 6):
        ws.cell(r, j).fill = fill_grand
        ws.cell(r, j).border = border
    r += 2
    if meta.get("notes"):
        ws.cell(r, 1, "Примечание:").font = f_bold
        r += 1
        ws.cell(r, 1, str(meta["notes"])).alignment = wrap
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def _row_fields(it):
    """Поддержка обоих форматов строк: из редактора (name/qty/price)
    и из старого калькулятора (Наименование товара/Количество/Цена)."""
    name = it.get("name") or it.get("Наименование товара", "")
    article = it.get("article", "") or it.get("Артикул", "")
    qty = _num(it.get("qty", it.get("Количество")))
    price = _num(it.get("price", it.get("Цена")))
    if it.get("Итого") is not None:
        itog = _num(it.get("Итого"))
    else:
        itog = round(qty * price, 2)
    return name, article, qty, price, itog


def _num(v):
    try:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return 0.0
        return float(v)
    except (TypeError, ValueError):
        return 0.0


# ======================================================================
# 4. Интерфейс (Streamlit)
# ======================================================================
import streamlit as st

st.set_page_config(page_title="ЭлектрикСмета", page_icon="🧾", layout="wide")
st.title("🧾 Калькулятор смет по прайс-листу")

init_db()


def _new_project():
    return {
        "meta": {"name": "Новый проект", "client": "", "note": ""},
        "materials": [],
        "works": [],
    }


if "project" not in st.session_state or not isinstance(st.session_state.project, dict):
    st.session_state.project = _new_project()
P = st.session_state.project


def _num(v, default=0.0):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return default
    return default if pd.isna(f) else f


def _tot(rows):
    return round(sum(_num(r.get("qty"), 0) * _num(r.get("price"), 0) for r in rows), 2)


def _fmt_rub(x):
    return f"{x:,.2f} руб.".replace(",", " ")


def _open_project():
    f = st.session_state.get("proj_zip")
    if f is None:
        return
    try:
        proj, prices = unpack_project_zip(f.getvalue())
        if isinstance(prices, list) and prices:
            restore_db(prices)
        st.session_state.project = {
            "meta": proj.get("meta") or _new_project()["meta"],
            "materials": proj.get("materials") or [],
            "works": proj.get("works") or [],
        }
        st.session_state.pop("mat_editor", None)
        st.session_state.pop("wrk_editor", None)
        st.session_state["open_ok"] = True
    except Exception as e:
        st.session_state["open_err"] = "Не удалось открыть файл проекта: " + str(e)


def _pick_option():
    """Выбор позиции из поиска: подставляет наименование, артикул, категорию и цену."""
    opts = st.session_state.get("pick_opts", [])
    i = st.session_state.get("pick", -1)
    if 0 <= i < len(opts):
        o = opts[i]
        st.session_state["add_name"] = o["name"]
        st.session_state["add_article"] = o.get("article") or ""
        st.session_state["add_cat"] = o.get("category") or ""
        st.session_state["add_price"] = float(o.get("price") or 0)
        st.session_state["pick"] = -1


def _fmt_opt(i):
    if i == -1:
        return "— выберите позицию —"
    o = st.session_state.get("pick_opts", [])[i]
    art = " · " + o["article"] if o.get("article") else ""
    return f"{o['name']}{art} — {_fmt_rub(float(o.get('price') or 0))}"


def _estimate_editor(rows, key, store):
    """Интерактивная таблица сметы. Галочка в первой колонке удаляет строку."""
    cols = ["🗑", "Наименование", "Артикул", "Кол-во", "Цена", "Итого"]
    data = [{
        "🗑": False,
        "Наименование": r.get("name", ""),
        "Артикул": r.get("article", ""),
        "Кол-во": _num(r.get("qty"), 0),
        "Цена": _num(r.get("price"), 0),
        "Итого": round(_num(r.get("qty"), 0) * _num(r.get("price"), 0), 2),
    } for r in rows]
    df = pd.DataFrame(data, columns=cols)
    edited = st.data_editor(
        df,
        key=key,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "🗑": st.column_config.CheckboxColumn("🗑", help="Отметьте, чтобы удалить строку"),
            "Кол-во": st.column_config.NumberColumn("Кол-во", min_value=0.0, step=0.5),
            "Цена": st.column_config.NumberColumn("Цена за ед.", min_value=0.0, step=10.0, format="%.2f"),
            "Итого": st.column_config.NumberColumn("Итого", disabled=True, format="%.2f"),
        },
    )
    if not edited.equals(df):
        new_rows = []
        for _, row in edited.iterrows():
            if bool(row["🗑"]):
                continue
            new_rows.append({
                "name": str(row["Наименование"] or ""),
                "article": str(row["Артикул"] or ""),
                "qty": _num(row["Кол-во"]),
                "price": _num(row["Цена"]),
            })
        st.session_state.project[store] = new_rows
        st.session_state.pop(key, None)
        st.rerun()


# ----------------------------------------------------------------------
# Сайдбар: проект, прайс-лист
# ----------------------------------------------------------------------
with st.sidebar:
    st.header("📁 Проект")
    meta = P["meta"]
    meta["name"] = st.text_input("Название проекта", value=meta.get("name") or "Новый проект", key="meta_name")
    meta["client"] = st.text_input("Клиент", value=meta.get("client") or "", key="meta_client")
    meta["note"] = st.text_area("Примечание", value=meta.get("note") or "", height=90, key="meta_note")

    if st.button("🆕 Новый проект", use_container_width=True):
        st.session_state.project = _new_project()
        st.session_state.pop("mat_editor", None)
        st.session_state.pop("wrk_editor", None)
        st.rerun()

    st.download_button(
        "💾 Сохранить проект (ZIP)",
        data=pack_project_zip(P["meta"], P["materials"], P["works"]),
        file_name=(re.sub(r"[^\w\-]+", "_", meta["name"] or "проект").strip("_") or "проект") + ".zip",
        mime="application/zip",
        use_container_width=True,
    )

    st.file_uploader("📂 Открыть проект (.zip)", type=["zip"], key="proj_zip", on_change=_open_project)
    if st.session_state.pop("open_ok", False):
        st.success("Проект открыт")
    _err = st.session_state.pop("open_err", None)
    if _err:
        st.error(_err)

    st.markdown("---")
    st.header("📊 Прайс-лист")
    st.caption("Позиций в базе: " + str(db_count()))
    st.radio("Режим импорта", ["Добавить к базе", "Заменить базу"], horizontal=True, key="imp_mode")
    uploaded = st.file_uploader("Файл Excel (.xlsx)", type=["xlsx", "xls"], key="price_file")
    if uploaded is not None and st.button("📥 Импортировать", use_container_width=True):
        try:
            items, cats = import_price_from_excel(uploaded.getvalue())
            if st.session_state.get("imp_mode") == "Заменить базу":
                clear_db()
            added = add_items(items)
            st.session_state["import_msg"] = (
                "ok",
                f"Готово: прочитано {len(items)}, добавлено {added} новых позиций, категорий: {len(cats)}.",
            )
        except Exception as e:
            st.session_state["import_msg"] = ("err", "Ошибка импорта: " + str(e))
        st.rerun()
    _msg = st.session_state.pop("import_msg", None)
    if _msg:
        if _msg[0] == "ok":
            st.success(_msg[1])
        else:
            st.error(_msg[1])

with st.sidebar.expander("🗄️ База прайса"):
    total, wp = db_stats()
    st.caption(f"Всего позиций: {total} · с ценой: {wp}")
    rows = get_all_prices()
    flt = st.text_input("Поиск по базе")
    if flt.strip():
        qq = flt.strip().casefold()
        rows = [r for r in rows if qq in r["Наименование"].casefold()
                or qq in (r["Артикул"] or "").casefold()]
    if rows:
        st.dataframe(pd.DataFrame(rows), hide_index=True, height=240)
    else:
        st.caption("База пуста — импортируйте прайс.")
# ----------------------------------------------------------------------
# Основной экран
# ----------------------------------------------------------------------
col_add, col_est = st.columns([1, 1.4])

with col_add:
    st.subheader("🔍 Подбор позиций")
    q = st.text_input("Поиск по названию или артикулу", key="q")
    options = find_options(q) if q.strip() else []
    st.session_state["pick_opts"] = options
    if q.strip():
        if options:
            st.selectbox(
                "Совпадений: " + str(len(options)),
                options=[-1] + list(range(len(options))),
                format_func=_fmt_opt,
                key="pick",
                on_change=_pick_option,
            )
        else:
            st.caption("Совпадений нет — заполните поля ниже вручную.")
    st.text_input("Наименование", key="add_name")
    st.text_input("Артикул", key="add_article")
    st.text_input("Категория", key="add_cat")
    c1, c2 = st.columns(2)
    c1.number_input("Количество", min_value=0.0, value=1.0, step=0.5, key="add_qty")
    c2.number_input("Цена за ед.", min_value=0.0, value=0.0, step=10.0, format="%.2f", key="add_price")
    st.radio("Куда добавить", ["Материалы", "Работы"], horizontal=True, key="add_kind")
    if st.button("➕ Добавить в смету", type="primary", use_container_width=True):
        _name = st.session_state.get("add_name", "").strip()
        if not _name:
            st.warning("Введите наименование позиции.")
        else:
            _row = {
                "name": _name,
                "article": st.session_state.get("add_article", "").strip(),
                "qty": _num(st.session_state.get("add_qty", 1), 1),
                "price": _num(st.session_state.get("add_price", 0), 0),
            }
            if st.session_state.get("add_kind") == "Работы":
                P["works"].append(_row)
                st.session_state.pop("wrk_editor", None)
            else:
                P["materials"].append(_row)
                st.session_state.pop("mat_editor", None)
            st.rerun()

with col_est:
    st.subheader("📋 Смета")

    st.markdown("**Материалы**")
    _estimate_editor(P["materials"], "mat_editor", "materials")
    st.markdown("**Итого по материалам: " + _fmt_rub(_tot(P["materials"])) + "**")

    st.markdown("---")
    st.markdown("**Работы**")
    _estimate_editor(P["works"], "wrk_editor", "works")
    st.markdown("**Итого по работам: " + _fmt_rub(_tot(P["works"])) + "**")

    st.metric("💰 Общая сумма (материалы + работы)",
              _fmt_rub(_tot(P["materials"]) + _tot(P["works"])))

    if st.button("🧹 Очистить смету"):
        P["materials"] = []
        P["works"] = []
        st.session_state.pop("mat_editor", None)
        st.session_state.pop("wrk_editor", None)
        st.rerun()

    xlsx_bytes = build_estimate_xlsx(meta, P["materials"], P["works"])
    safe = re.sub(r"[^\w\-]+", "_", meta.get("name") or "Смета").strip("_") or "Смета"
    st.download_button(
        "📄 Выгрузить смету в Excel",
        data=xlsx_bytes,
        file_name=f"Смета_{safe}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    zip_bytes = pack_project_zip(meta, P["materials"], P["works"])
    st.sidebar.download_button(
        "💾 Сохранить проект в ZIP",
        data=zip_bytes,
        file_name=f"Проект_{safe}.zip",
        mime="application/zip",
        use_container_width=True,
    )
