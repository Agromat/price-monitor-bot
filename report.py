"""
Аналітика моніторингу цін конкурентів.

На вхід: щотижневий Excel-файл моніторингу (аркуш «Ціни конкурентів»:
Код товара, Назва, Сегмент, Бренд, Статус, Наша ціна + по колонці на кожного конкурента).
На вихід: тексти для Telegram і два Excel-файли.

Правила (звірені з PDF-звітом і листами аналітика від 25.11.2026):
- порушення = ціна конкурента нижча за нашу (будь-яка різниця);
- «у межах 1 грн» = різниця від 0 до 1 грн включно;
- відхилення від медіани/мін. ціни = (ціна конкурента − наша) / ціна конкурента;
- «В медіані» = наша ціна ≤ медіани цін конкурентів;
- середній % демпінгу магазину = середнє (наша − конкурент) / наша по його порушеннях;
- загальний середній % = середнє (наша − мін. ціна) / наша по SKU з порушеннями;
- списки ВТМ по конкурентах — лише товари в наявності (неактивні виключено).
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import date
from html import escape

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Колонки, які не є конкурентами
META_COLUMNS = {
    "ID товара", "Код товара", "Артикул", "Назва", "Категорія", "Сегмент", "Бренд", "Статус",
    "Наша ціна", "Кількість співпадінь", "Кількість порушень", "Медіана", "В / не в медіані",
    "Відхилення від медіани", "Мін. ціна", "Відхилення від мін ціни", "Мін. ціна джерело",
}
REQUIRED = ["Код товара", "Назва", "Сегмент", "Наша ціна"]
WITHIN_UAH = 1.0  # «у межах 1 грн»
TOP_N = 25

BLUE = "0154A4"
YELLOW = "E7B510"


class ReportError(Exception):
    """Помилка з поясненням для людини."""


# ---------------------------------------------------------------------------
# Завантаження й підготовка даних
# ---------------------------------------------------------------------------
def load_prices(data: bytes) -> pd.DataFrame:
    try:
        xls = pd.ExcelFile(io.BytesIO(data))
    except Exception as e:
        raise ReportError("Не можу відкрити файл. Надішли Excel (.xlsx).") from e

    sheets = ["Ціни конкурентів"] + [s for s in xls.sheet_names if s != "Ціни конкурентів"]
    for sheet in sheets:
        if sheet not in xls.sheet_names:
            continue
        df = xls.parse(sheet)
        df.columns = [str(c).strip() for c in df.columns]
        if all(c in df.columns for c in REQUIRED):
            return df
    raise ReportError(
        "У файлі не знайдено аркуша з цінами конкурентів. Потрібні колонки: "
        + ", ".join(REQUIRED)
        + " і по колонці на кожного конкурента (як у файлі competitor-prices-full)."
    )


def competitor_columns(df: pd.DataFrame) -> list[str]:
    comps = []
    for c in df.columns:
        if c in META_COLUMNS or c.startswith("Unnamed"):
            continue
        values = pd.to_numeric(df[c], errors="coerce")
        if values.notna().sum() > 0:
            comps.append(c)
    if not comps:
        raise ReportError("У файлі не знайдено колонок з цінами конкурентів.")
    return comps


def prepare(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """Рахує все потрібне самостійно з цін конкурентів, щоб не залежати від формул у файлі."""
    comps = competitor_columns(df)
    d = df.copy()
    d["Код товара"] = pd.to_numeric(d["Код товара"], errors="coerce")
    d = d[d["Код товара"].notna()].copy()
    d["Код товара"] = d["Код товара"].astype("int64")
    d = d.drop_duplicates("Код товара")
    for c in comps + ["Наша ціна"]:
        d[c] = pd.to_numeric(d[c], errors="coerce")
    d = d[d["Наша ціна"].notna()].copy()

    seg = d["Сегмент"].fillna("").astype(str)
    d["_cat"] = seg.str.contains("Плитк", case=False).map({True: "Плитка", False: "Сантехніка"})
    d["_vtm"] = seg.str.contains("ВТМ", case=False)
    d["_active"] = d.get("Статус", pd.Series("", index=d.index)).fillna("").astype(str).str.lower() != "inactive"

    prices = d[comps]
    our = d["Наша ціна"]
    d["_matches"] = prices.notna().sum(axis=1)
    below = prices.lt(our, axis=0) & prices.notna()
    d["_viol"] = below.sum(axis=1)
    d["_median"] = prices.median(axis=1)
    d["_min"] = prices.min(axis=1)
    d["_min_src"] = prices.idxmin(axis=1, skipna=True).where(d["_matches"] > 0)
    d["_dev_med"] = (d["_median"] - our) / d["_median"]
    d["_dev_min"] = (d["_min"] - our) / d["_min"]
    d["_in_median"] = our <= d["_median"]
    return d, comps


# ---------------------------------------------------------------------------
# Розрахунки
# ---------------------------------------------------------------------------
@dataclass
class Report:
    report_date: str
    df: pd.DataFrame
    comps: list[str]
    stores: pd.DataFrame = field(default=None)
    vtm_by_comp: dict = field(default_factory=dict)
    vtm_summary: pd.DataFrame = field(default=None)
    changes: dict | None = None


def store_table(d: pd.DataFrame, comps: list[str]) -> pd.DataFrame:
    our = d["Наша ціна"]
    rows = []
    for c in comps:
        has = d[c].notna()
        below = has & (d[c] < our)
        dump = ((our - d[c]) / our)[below]
        rows.append({
            "Магазин": c,
            "Співпадінь": int(has.sum()),
            "SKU з ціною нижче": int(below.sum()),
            "з них плитка": int((below & (d["_cat"] == "Плитка")).sum()),
            "з них сантехніка": int((below & (d["_cat"] == "Сантехніка")).sum()),
            "Середній % демпінгу": float(dump.mean()) if len(dump) else 0.0,
        })
    t = pd.DataFrame(rows)
    viol = d["_viol"] > 0
    total_dump = ((our - d["_min"]) / our)[viol]
    t.loc[len(t)] = {
        "Магазин": "Усього",
        "Співпадінь": int((d["_matches"] > 0).sum()),
        "SKU з ціною нижче": int(viol.sum()),
        "з них плитка": int((viol & (d["_cat"] == "Плитка")).sum()),
        "з них сантехніка": int((viol & (d["_cat"] == "Сантехніка")).sum()),
        "Середній % демпінгу": float(total_dump.mean()) if len(total_dump) else 0.0,
    }
    return t


def vtm_violations(d: pd.DataFrame, comps: list[str]) -> tuple[dict, pd.DataFrame]:
    """Порушення ВТМ по кожному конкуренту (лише товари в наявності)."""
    base = d[d["_vtm"] & d["_active"]]
    by_comp, summary = {}, []
    for c in comps:
        b = base[base[c].notna() & (base[c] < base["Наша ціна"])].copy()
        if b.empty:
            continue
        b["Ціна конкурента"] = b[c]
        b["Різниця, грн"] = (b["Наша ціна"] - b[c]).round(2)
        b["Різниця, %"] = b["Різниця, грн"] / b["Наша ціна"]
        b["Статус порушення"] = b["Різниця, грн"].le(WITHIN_UAH).map({True: "у межах 1 грн", False: "критичне"})
        b = b.sort_values(["Статус порушення", "Різниця, %"], ascending=[True, False])
        by_comp[c] = b
        row = {"Конкурент": c}
        for cat in ["Сантехніка", "Плитка"]:
            x = b[b["_cat"] == cat]
            row[f"{cat} ВТМ: критичні"] = int((x["Статус порушення"] == "критичне").sum())
            row[f"{cat} ВТМ: у межах 1 грн"] = int((x["Статус порушення"] == "у межах 1 грн").sum())
        summary.append(row)
    s = pd.DataFrame(summary)
    if not s.empty:
        s = s.sort_values(["Сантехніка ВТМ: критичні", "Плитка ВТМ: критичні"], ascending=False)
    return by_comp, s


def pairs_below(d: pd.DataFrame, comps: list[str]) -> pd.DataFrame:
    """Усі пари (товар, конкурент), де конкурент дешевший."""
    frames = []
    for c in comps:
        b = d[d[c].notna() & (d[c] < d["Наша ціна"])]
        frames.append(pd.DataFrame({"Код товара": b["Код товара"], "Конкурент": c,
                                    "Ціна конкурента": b[c], "Наша ціна": b["Наша ціна"]}))
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(
        columns=["Код товара", "Конкурент", "Ціна конкурента", "Наша ціна"])


def week_changes(cur: pd.DataFrame, prev: pd.DataFrame, comps: list[str], prev_comps: list[str]) -> dict:
    common_comps = [c for c in comps if c in prev_comps]
    info = cur.set_index("Код товара")[["Назва", "Бренд", "Сегмент", "_cat", "_vtm"]]

    p_now = pairs_below(cur, comps)
    p_before = pairs_below(prev, prev_comps)
    key = ["Код товара", "Конкурент"]
    m = p_now.merge(p_before[key], on=key, how="left", indicator=True)
    new = m[m["_merge"] == "left_only"].drop(columns="_merge")
    m2 = p_before.merge(p_now[key], on=key, how="left", indicator=True)
    resolved = m2[m2["_merge"] == "left_only"].drop(columns="_merge")
    # усунені тільки серед товарів, які досі є в моніторингу
    resolved = resolved[resolved["Код товара"].isin(cur["Код товара"])]

    for t in (new, resolved):
        t["Різниця, грн"] = (t["Наша ціна"] - t["Ціна конкурента"]).round(2)
        t["Різниця, %"] = t["Різниця, грн"] / t["Наша ціна"]
    new = new.join(info, on="Код товара").sort_values("Різниця, %", ascending=False)
    resolved = resolved.join(info, on="Код товара")

    # зміни цін конкурентів і наших
    both = cur.set_index("Код товара").join(prev.set_index("Код товара"), rsuffix="_prev", how="inner")
    comp_moves = []
    for c in common_comps:
        a, b = both[c], both[f"{c}_prev"]
        ok = a.notna() & b.notna()
        comp_moves.append({"Конкурент": c, "Знизив ціну": int((ok & (a < b)).sum()),
                           "Підняв ціну": int((ok & (a > b)).sum())})
    comp_moves = pd.DataFrame(comp_moves).sort_values("Знизив ціну", ascending=False) if comp_moves else pd.DataFrame()
    our_a, our_b = both["Наша ціна"], both["Наша ціна_prev"]

    def viol_skus(x):
        return {cat: int(((x["_viol"] > 0) & (x["_cat"] == cat)).sum()) for cat in ["Плитка", "Сантехніка"]}

    return {
        "new": new, "resolved": resolved, "comp_moves": comp_moves,
        "our_up": int((our_a > our_b).sum()), "our_down": int((our_a < our_b).sum()),
        "viol_now": viol_skus(cur), "viol_before": viol_skus(prev),
        "added_skus": int((~cur["Код товара"].isin(prev["Код товара"])).sum()),
        "removed_skus": int((~prev["Код товара"].isin(cur["Код товара"])).sum()),
    }


def report_date_from(filename: str | None) -> str:
    name = filename or ""
    m = re.search(r"(20\d{2})[-_.](\d{2})[-_.](\d{2})", name)
    if m:
        return f"{m.group(3)}.{m.group(2)}.{m.group(1)}"
    m = re.search(r"(\d{2})[-_.]?(\d{2})[-_.]?(20\d{2})", name)
    if m:
        return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
    return date.today().strftime("%d.%m.%Y")


def build_report(data: bytes, filename: str | None = None,
                 prev_data: bytes | None = None) -> Report:
    cur, comps = prepare(load_prices(data))
    r = Report(report_date=report_date_from(filename), df=cur, comps=comps)
    r.stores = store_table(cur, comps)
    r.vtm_by_comp, r.vtm_summary = vtm_violations(cur, comps)
    if prev_data:
        prev, prev_comps = prepare(load_prices(prev_data))
        r.changes = week_changes(cur, prev, comps, prev_comps)
    return r


# ---------------------------------------------------------------------------
# Тексти для Telegram (HTML)
# ---------------------------------------------------------------------------
def pct(x: float, digits: int = 0) -> str:
    return f"{x * 100:.{digits}f}%".replace(".", ",")


def num(x: float) -> str:
    return f"{x:,.0f}".replace(",", " ")


def short(name: str, n: int) -> str:
    name = str(name)
    return name if len(name) <= n else name[: n - 1] + "…"


def delta(now: int, before: int) -> str:
    d = now - before
    return "без змін" if d == 0 else (f"+{d}" if d > 0 else f"{d}")


def median_lines(d: pd.DataFrame) -> list[str]:
    out = []
    for cat in ["Плитка", "Сантехніка"]:
        g = d[d["_cat"] == cat]
        g = g[g["_median"].notna()]
        over = g[~g["_in_median"]]
        if len(g) == 0:
            continue
        avg = -over["_dev_med"].mean() if len(over) else 0
        out.append(f"• {cat}: {len(over)} з {len(g)} SKU ({pct(len(over) / len(g))}) дорожчі за медіану, "
                   f"у середньому на {pct(avg)}")
    return out


def summary_text(r: Report) -> str:
    d = r.df
    lines = [f"<b>📊 Моніторинг цін конкурентів на {r.report_date}</b>", ""]
    lines.append(f"SKU у моніторингу: <b>{num(len(d))}</b>, з них ВТМ: {num(d['_vtm'].sum())}. "
                 f"Конкурентів: {len(r.comps)}.")
    for cat in ["Плитка", "Сантехніка"]:
        g = d[d["_cat"] == cat]
        v = int((g["_viol"] > 0).sum())
        if len(g):
            lines.append(f"• {cat}: {num(len(g))} SKU, з порушенням <b>{num(v)}</b> ({pct(v / len(g))})")
    lines += ["", "<b>Наша ціна вища за медіану ринку (без ВТМ)</b>"] + median_lines(d[~d["_vtm"]])
    lines += ["", "<b>ВТМ</b>"] + median_lines(d[d["_vtm"]])
    return "\n".join(lines)


def stores_text(r: Report) -> str:
    t = r.stores
    w = 13  # вузька таблиця, щоб читалася на телефоні
    head = f"{'Магазин':<{w}}{'Збіг':>5}{'Нижче':>6}{'Плит':>5}{'Сант':>5}{'Демп':>5}"
    rows = [head, "─" * len(head)]
    for _, x in t.iterrows():
        if x["Магазин"] == "Усього":
            rows.append("─" * len(head))
        rows.append(f"{short(x['Магазин'], w - 1):<{w}}{x['Співпадінь']:>5}{x['SKU з ціною нижче']:>6}"
                    f"{x['з них плитка']:>5}{x['з них сантехніка']:>5}{pct(x['Середній % демпінгу']):>5}")
    return ("<b>🏪 Магазини: де ціна нижча за нашу</b>\n"
            "<pre>" + escape("\n".join(rows)) + "</pre>\n"
            "<i>Збіг — товарів знайдено в магазині; Нижче — з них дешевше, ніж у нас; "
            "Демп — середній % демпінгу.</i>")


def vtm_text(r: Report) -> str:
    s = r.vtm_summary
    if s is None or s.empty:
        return "<b>🏷 Порушення ВТМ по конкурентах</b>\nПорушень ВТМ немає 🎉"
    w = 13
    head = f"{'Конкурент':<{w}}{'Сант':>5}{'≤1грн':>6}{'Плит':>5}{'≤1грн':>6}"
    rows = [head, "─" * len(head)]
    for _, x in s.iterrows():
        rows.append(f"{short(x['Конкурент'], w - 1):<{w}}{x['Сантехніка ВТМ: критичні']:>5}"
                    f"{x['Сантехніка ВТМ: у межах 1 грн']:>6}"
                    f"{x['Плитка ВТМ: критичні']:>5}{x['Плитка ВТМ: у межах 1 грн']:>6}")
    return ("<b>🏷 Порушення ВТМ по конкурентах</b> (товари в наявності)\n"
            "<pre>" + escape("\n".join(rows)) + "</pre>\n"
            "<i>Сант/Плит — критичні порушення (різниця понад 1 грн), ≤1грн — у межах 1 грн. "
            "Списки по кожному конкуренту — у файлі нижче.</i>")


def changes_text(r: Report) -> str:
    c = r.changes
    if c is None:
        return ("<b>📈 Зміни за тиждень</b>\nЦе перший файл у цьому чаті, тож порівнювати поки нема з чим. "
                "Зміни з'являться, коли надішлеш файл наступного тижня.")
    lines = ["<b>📈 Зміни за тиждень</b>"]
    for cat in ["Плитка", "Сантехніка"]:
        lines.append(f"• SKU з порушенням, {cat.lower()}: {c['viol_now'][cat]} "
                     f"({delta(c['viol_now'][cat], c['viol_before'][cat])})")
    new, res = c["new"], c["resolved"]
    lines.append(f"• Нових порушень: <b>{len(new)}</b> (з них ВТМ: {int(new['_vtm'].sum()) if len(new) else 0}), "
                 f"усунено: <b>{len(res)}</b>")
    if len(c["comp_moves"]):
        top = c["comp_moves"].head(3)
        moves = ", ".join(f"{escape(x['Конкурент'])} ({x['Знизив ціну']})" for _, x in top.iterrows() if x["Знизив ціну"] > 0)
        if moves:
            lines.append(f"• Найбільше знизили ціни: {moves}")
    lines.append(f"• Наші ціни: підняли на {c['our_up']} SKU, знизили на {c['our_down']} SKU")
    if c["added_skus"] or c["removed_skus"]:
        lines.append(f"• У моніторингу: +{c['added_skus']} нових SKU, −{c['removed_skus']} прибраних")
    vtm_new = new[new["_vtm"] & (new["Різниця, грн"] > WITHIN_UAH)].head(5) if len(new) else new
    if len(vtm_new):
        lines += ["", "<b>Нові критичні порушення ВТМ (топ-5):</b>"]
        for _, x in vtm_new.iterrows():
            lines.append(f"• {escape(str(x['Назва']))[:70]} — {escape(x['Конкурент'])}: "
                         f"{num(x['Ціна конкурента'])} проти {num(x['Наша ціна'])} грн (−{pct(x['Різниця, %'])})")
    return "\n".join(lines)


def telegram_messages(r: Report) -> list[str]:
    return [summary_text(r), stores_text(r), vtm_text(r), changes_text(r)]


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor=BLUE)
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor="E8EEF7")
CRIT_FILL = PatternFill("solid", fgColor="FDE2E1")
THIN = Side(style="thin", color="D0D7E2")


def safe_sheet_name(name: str, used: set) -> str:
    n = re.sub(r"[\[\]:*?/\\]", " ", str(name))[:31] or "Аркуш"
    base, i = n, 2
    while n in used:
        n = f"{base[:28]} {i}"
        i += 1
    used.add(n)
    return n


def write_table(ws, df: pd.DataFrame, start_row: int = 1, pct_cols=(), money_cols=(), widths=None,
                fills=None):
    cols = list(df.columns)
    for j, c in enumerate(cols, 1):
        cell = ws.cell(row=start_row, column=j, value=c)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for i, row in enumerate(df.itertuples(index=False), start_row + 1):
        fill = fills[i - start_row - 1] if fills is not None else None
        for j, v in enumerate(row, 1):
            if isinstance(v, float) and pd.isna(v):
                v = None
            cell = ws.cell(row=i, column=j, value=v)
            cell.border = Border(bottom=THIN)
            if cols[j - 1] in pct_cols:
                cell.number_format = "0.0%"
            elif cols[j - 1] in money_cols:
                cell.number_format = "#,##0.00"
            if fill is not None:
                cell.fill = fill
    for j, c in enumerate(cols, 1):
        w = (widths or {}).get(c)
        if w is None:
            longest_word = max(len(x) for x in str(c).split()) if str(c).split() else 4
            sample = [int(longest_word * 1.3) + 3] + [len(str(v)) + 2 for v in df[c].head(200)]
            w = min(max(sample), 60)
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[start_row].height = 32
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    if len(df):
        ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(cols))}{start_row + len(df)}"


def top_table(d: pd.DataFrame, mask) -> pd.DataFrame:
    t = d[mask & (d["_viol"] > 0)].sort_values("_dev_min").head(TOP_N)
    return pd.DataFrame({
        "Код товара": t["Код товара"], "Бренд": t.get("Бренд"), "Назва": t["Назва"],
        "Порушень / співпадінь": t["_viol"].astype(str) + " / " + t["_matches"].astype(str),
        "Наша ціна": t["Наша ціна"], "Медіана": t["_median"], "Відхилення від медіани": t["_dev_med"],
        "Мін. ціна": t["_min"], "Відхилення від мін. ціни": t["_dev_min"], "Мін. ціна: джерело": t["_min_src"],
    })


def vtm_workbook(r: Report) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Зведення"
    used = {"Зведення"}
    ws["A1"] = f"Порушення цін ВТМ по конкурентах на {r.report_date}"
    ws["A1"].font = Font(bold=True, size=14, color=BLUE)
    ws["A2"] = "Лише товари в наявності. Критичне — різниця понад 1 грн; у межах 1 грн — до 1 грн включно."
    ws["A2"].font = Font(italic=True, color="666666")
    if r.vtm_summary is not None and not r.vtm_summary.empty:
        write_table(ws, r.vtm_summary, start_row=4, widths={"Конкурент": 22})
        ws.freeze_panes = None
    cols = ["Код товара", "Артикул", "Назва", "Бренд", "Сегмент", "Наша ціна", "Ціна конкурента",
            "Різниця, грн", "Різниця, %", "Статус порушення"]
    for comp, b in r.vtm_by_comp.items():
        sh = wb.create_sheet(safe_sheet_name(comp, used))
        t = b[[c for c in cols if c in b.columns]].rename(columns={"Ціна конкурента": comp})
        fills = [CRIT_FILL if s == "критичне" else None for s in b["Статус порушення"]]
        write_table(sh, t, pct_cols={"Різниця, %"}, money_cols={"Наша ціна", comp, "Різниця, грн"},
                    widths={"Назва": 60, "Сегмент": 16}, fills=fills)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def full_workbook(r: Report) -> bytes:
    d = r.df
    wb = Workbook()
    ws = wb.active
    ws.title = "Зведення"
    used = {"Зведення"}
    ws["A1"] = f"Моніторинг цін конкурентів на {r.report_date}"
    ws["A1"].font = Font(bold=True, size=14, color=BLUE)
    rows = [("SKU у моніторингу", len(d)), ("з них ВТМ", int(d["_vtm"].sum())), ("Конкурентів", len(r.comps))]
    for cat in ["Плитка", "Сантехніка"]:
        g = d[d["_cat"] == cat]
        v = int((g["_viol"] > 0).sum())
        rows += [(f"{cat}: SKU", len(g)), (f"{cat}: з порушенням", v),
                 (f"{cat}: частка з порушенням", v / len(g) if len(g) else 0)]
    for vtm_flag, label in [(False, "без ВТМ"), (True, "ВТМ")]:
        for cat in ["Плитка", "Сантехніка"]:
            g = d[(d["_cat"] == cat) & (d["_vtm"] == vtm_flag) & d["_median"].notna()]
            over = g[~g["_in_median"]]
            rows += [(f"{cat} {label}: ціна вища за медіану, SKU", len(over)),
                     (f"{cat} {label}: у середньому вища на", -over["_dev_med"].mean() if len(over) else 0)]
    for i, (k, v) in enumerate(rows, 3):
        ws.cell(row=i, column=1, value=k)
        c = ws.cell(row=i, column=2, value=v)
        if "частка" in k or "вища на" in k:
            c.number_format = "0.0%"
    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 14

    sh = wb.create_sheet(safe_sheet_name("Магазини", used))
    write_table(sh, r.stores, pct_cols={"Середній % демпінгу"}, widths={"Магазин": 22})
    last = sh.max_row
    for j in range(1, sh.max_column + 1):
        sh.cell(row=last, column=j).fill = TOTAL_FILL
        sh.cell(row=last, column=j).font = Font(bold=True)

    if r.changes is not None:
        c = r.changes
        cols = ["Код товара", "Назва", "Бренд", "Сегмент", "Конкурент", "Наша ціна", "Ціна конкурента",
                "Різниця, грн", "Різниця, %"]
        for title, t in [("Нові порушення", c["new"]), ("Усунені порушення", c["resolved"])]:
            sh = wb.create_sheet(safe_sheet_name(title, used))
            write_table(sh, t[[x for x in cols if x in t.columns]], pct_cols={"Різниця, %"},
                        money_cols={"Наша ціна", "Ціна конкурента", "Різниця, грн"}, widths={"Назва": 60})
        if len(c["comp_moves"]):
            sh = wb.create_sheet(safe_sheet_name("Зміни цін конкурентів", used))
            write_table(sh, c["comp_moves"], widths={"Конкурент": 22})

    pct_cols = {"Відхилення від медіани", "Відхилення від мін. ціни"}
    money = {"Наша ціна", "Медіана", "Мін. ціна"}
    for title, mask in [("Топ плитка", (d["_cat"] == "Плитка") & ~d["_vtm"]),
                        ("Топ сантехніка", (d["_cat"] == "Сантехніка") & ~d["_vtm"]),
                        ("Топ ВТМ плитка", (d["_cat"] == "Плитка") & d["_vtm"]),
                        ("Топ ВТМ сантехніка", (d["_cat"] == "Сантехніка") & d["_vtm"])]:
        sh = wb.create_sheet(safe_sheet_name(title, used))
        write_table(sh, top_table(d, mask), pct_cols=pct_cols, money_cols=money, widths={"Назва": 60})

    # Усі SKU з розрахованими полями
    base_cols = [c for c in ["Код товара", "Артикул", "Назва", "Категорія", "Сегмент", "Бренд", "Статус",
                             "Наша ціна"] if c in d.columns]
    full = d[base_cols].copy()
    full["Співпадінь"] = d["_matches"]
    full["Порушень"] = d["_viol"]
    full["Медіана"] = d["_median"]
    full["В медіані"] = d["_in_median"].map({True: "так", False: "ні"})
    full["Відхилення від медіани"] = d["_dev_med"]
    full["Мін. ціна"] = d["_min"]
    full["Відхилення від мін. ціни"] = d["_dev_min"]
    full["Мін. ціна: джерело"] = d["_min_src"]
    for comp in r.comps:
        full[comp] = d[comp]
    full = full.sort_values(["Порушень", "Відхилення від мін. ціни"], ascending=[False, True])
    sh = wb.create_sheet(safe_sheet_name("Усі SKU", used))
    write_table(sh, full, pct_cols=pct_cols, money_cols=money | set(r.comps),
                widths={"Назва": 60, **{c: 12 for c in r.comps}})

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
