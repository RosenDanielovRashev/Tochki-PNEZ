# Точки по ос → PNEZ (txt за импорт в Civil 3D)
# Чете Excel файловете от плъгина „Точки по ос“ (PTSALIGN / PTSKLIK),
# подрежда по пикет, маха повторените пикети, номерира точките
# отляво надясно и по нарастване на пикета и дава txt: Point,N,E,Z
import io
import re

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Точки → PNEZ", page_icon="📍", layout="wide")


def station_value(text):
    """'2+450' -> 2450.0; '0+184.4' -> 184.4; '-0+010' -> -10.0; число -> число."""
    if text is None or (isinstance(text, float) and pd.isna(text)):
        return None
    if isinstance(text, (int, float)):
        return float(text)
    t = str(text).strip().replace(",", ".")
    m = re.fullmatch(r"(-?)(\d+)\+(\d+(?:\.\d+)?)", t)
    if m:
        v = float(m.group(2)) * 1000 + float(m.group(3))
        return -v if m.group(1) else v
    try:
        return float(t)
    except ValueError:
        return None


def number(v):
    """Число от клетка; '-' и празно -> None."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace(",", ".")
    if t in ("", "-"):
        return None
    try:
        return float(t)
    except ValueError:
        return None


def point_groups(columns):
    """Групи (име, колона N, колона E, колона Z) в реда на колоните = отляво надясно."""
    groups = []
    for c in columns:
        c = str(c)
        if c.endswith(" N"):
            name = c[:-2]
            e, z = name + " E", name + " Z"
            if e in columns and z in columns:
                groups.append((name, c, e, z))
    return groups


def read_file(uploaded):
    df = pd.read_excel(uploaded, sheet_name=0, dtype=object)
    df.columns = [str(c).strip() for c in df.columns]
    if "Пикет" not in df.columns:
        raise ValueError("няма колона „Пикет“ — това не е файл от „Точки по ос“")
    groups = point_groups(list(df.columns))
    if not groups:
        raise ValueError("няма колони N / E / Z")
    rows = []
    for _, r in df.iterrows():
        sta = station_value(r["Пикет"])
        if sta is None:
            continue
        pts = []
        for name, cn, ce, cz in groups:
            pts.append((name, number(r[cn]), number(r[ce]), number(r[cz])))
        rows.append({"Пикет": str(r["Пикет"]).strip(), "sta": sta, "pts": pts})
    return rows, [g[0] for g in groups]


def fmt(v, d):
    return f"{v:.{d}f}"


st.title("📍 Точки по ос → PNEZ")
st.caption(
    "Excel файлове от „Точки към Excel“ / „Точки с клик“ → подредени по пикет, без повторения, "
    "номерирани отляво надясно → txt за импорт на точки (Point, N, E, Z)."
)

files = st.file_uploader("Excel файлове (.xlsx) — може няколко", type=["xlsx"], accept_multiple_files=True)

c1, c2, c3, c4 = st.columns(4)
start_no = c1.number_input("Първи номер", min_value=1, value=1, step=1)
sep_name = c2.selectbox("Разделител", ["запетая  ,", "интервал", "табулация", "точка и запетая  ;"])
no_z = c3.selectbox("Точка без Z (извън повърхнината)", ["пропусни", "запиши със Z = 0"])
dec_z = c4.selectbox("Знаци след запетаята за Z", [3, 4], index=0)
with_desc = st.checkbox("Добави описание (Ляво 2, Ос …) — формат PNEZD", value=False)

if not files:
    st.info("Качи един или повече файла Tochki_po_os.xlsx / Tochki_izbrani.xlsx.")
    st.stop()

all_rows = []
for f in files:
    try:
        rows, names = read_file(f)
    except Exception as ex:  # грешен файл
        st.error(f"{f.name}: {ex}")
        continue
    for r in rows:
        r["file"] = f.name
    all_rows.extend(rows)
    st.write(f"✔ **{f.name}** — {len(rows)} пикета; точки: {', '.join(names)}")

if not all_rows:
    st.stop()

# 1) подреждане по пикет
all_rows.sort(key=lambda r: r["sta"])

# 2) повторени пикети (до 1 см) — остава първият
unique, dups, differ = [], [], []
for r in all_rows:
    if unique and abs(r["sta"] - unique[-1]["sta"]) < 0.01:
        prev = unique[-1]
        same = all(
            all((a is None and b is None) or (a is not None and b is not None and abs(a - b) < 0.0005)
                for a, b in zip(p[1:], q[1:]))
            for p, q in zip(prev["pts"], r["pts"])
        ) and len(prev["pts"]) == len(r["pts"])
        dups.append(r)
        if not same:
            differ.append((prev, r))
        continue
    unique.append(r)

# 3) номериране: по пикет, отляво надясно
sep = {"запетая  ,": ",", "интервал": " ", "табулация": "\t", "точка и запетая  ;": ";"}[sep_name]
lines, table, skipped = [], [], []
n = int(start_no)
for r in unique:
    for name, N, E, Z in r["pts"]:
        if N is None or E is None:
            continue  # "-" (съвпада с Ляво/Дясно 1) или няма ръб
        if Z is None:
            if no_z == "пропусни":
                skipped.append(f"{r['Пикет']} {name}")
                continue
            Z = 0.0
        parts = [str(n), fmt(N, 4), fmt(E, 4), fmt(Z, dec_z)]
        if with_desc:
            parts.append(f"{name.split(' (')[0]} {r['Пикет']}")
        lines.append(sep.join(parts))
        table.append({"Point": n, "N": round(N, 4), "E": round(E, 4), "Z": round(Z, dec_z),
                      "Пикет": r["Пикет"], "Точка": name})
        n += 1

st.divider()
m1, m2, m3, m4 = st.columns(4)
m1.metric("Пикети", len(unique))
m2.metric("Махнати повторения", len(dups))
m3.metric("Точки", len(table))
m4.metric("Пропуснати без Z", len(skipped))

if dups:
    st.warning("Махнати повторени пикети: " + ", ".join(f"{d['Пикет']} ({d['file']})" for d in dups))
for a, b in differ:
    st.error(f"Пикет {a['Пикет']} е два пъти с РАЗЛИЧНИ стойности ({a['file']} / {b['file']}) — оставен е първият. Провери.")
if skipped:
    st.warning("Без Z (пропуснати): " + ", ".join(skipped))

txt = "\r\n".join(lines) + "\r\n"
name = "Tochki_PNEZD.txt" if with_desc else "Tochki_PNEZ.txt"
st.download_button("⬇ Свали txt за импорт", data=txt.encode("utf-8"), file_name=name,
                   mime="text/plain", type="primary")

st.dataframe(pd.DataFrame(table), hide_index=True, width="stretch")

with st.expander("Как да ги вкарам в Civil 3D"):
    st.markdown(
        "1. **Insert → Points from File** (или командата `IMPORTPOINTS`).\n"
        "2. Формат: **PNEZ (comma delimited)** — ако си избрал запетая "
        "(с описание: **PNEZD (comma delimited)**; при интервал — *space delimited*).\n"
        "3. Избери свалените `.txt` и **OK**.\n\n"
        "Ако в чертежа вече има точки със същите номера, Civil пита какво да прави — "
        "смени „Първи номер“ тук."
    )
