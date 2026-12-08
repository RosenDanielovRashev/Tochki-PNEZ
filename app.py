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
    "номерирани отляво надясно → txt за импорт на точки (Point, N, E, Z). "
    "От „Точки избрани“ (допълнителните по кривата) се взимат само Ляво 2 и Дясно 2."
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

ORDER = {"Ляво 2": 0, "Ляво 1": 1, "Ос": 2, "Дясно 1": 3, "Дясно 2": 4}


def short(name):
    return name.split(" (")[0]


def is_izbrani(fname):
    return "tochki_izbrani" in fname.lower().replace(" ", "_")


pts_all = []  # (пикет, ред отляво надясно, име, N, E, Z, пикет текст, файл)
for f in files:
    try:
        rows, names = read_file(f)
    except Exception as ex:  # грешен файл
        st.error(f"{f.name}: {ex}")
        continue
    # „Точки избрани“ (PTSKLIK) = допълнителни точки по кривата → само ръбовете Ляво 2 / Дясно 2
    default = [x for x in names if short(x) in ("Ляво 2", "Дясно 2")] if is_izbrani(f.name) else names
    take = st.multiselect(f"**{f.name}** — {len(rows)} пикета. Кои точки да се вземат:",
                          names, default=default, key="take_" + f.name)
    for r in rows:
        for name, N, E, Z in r["pts"]:
            if name in take:
                pts_all.append((r["sta"], ORDER.get(short(name), 9), name, N, E, Z, r["Пикет"], f.name))

if not pts_all:
    st.stop()

# 1) подреждане: по пикет, после отляво надясно
pts_all.sort(key=lambda p: (round(p[0], 2), p[1]))

# 2) повторения: една и съща точка (Ляво 2, Ос …) на един и същ пикет (до 1 см) — остава първата
unique, dups, differ = [], [], []
for p in pts_all:
    prev = None
    for q in reversed(unique):
        if p[0] - q[0] >= 0.01:
            break
        if short(q[2]) == short(p[2]):
            prev = q
            break
    if prev is None:
        unique.append(p)
        continue
    dups.append(p)
    same = all((a is None and b is None) or (a is not None and b is not None and abs(a - b) < 0.0005)
               for a, b in zip(prev[3:6], p[3:6]))
    if not same:
        differ.append((prev, p))

# 3) номериране: по пикет, отляво надясно
sep = {"запетая  ,": ",", "интервал": " ", "табулация": "\t", "точка и запетая  ;": ";"}[sep_name]
lines, table, skipped = [], [], []
n = int(start_no)
stations = set()
for sta, _, name, N, E, Z, pk, fname in unique:
    if N is None or E is None:
        continue  # "-" (съвпада с Ляво/Дясно 1) или няма ръб
    if Z is None:
        if no_z == "пропусни":
            skipped.append(f"{pk} {short(name)}")
            continue
        Z = 0.0
    parts = [str(n), fmt(N, 4), fmt(E, 4), fmt(Z, dec_z)]
    if with_desc:
        parts.append(f"{short(name)} {pk}")
    lines.append(sep.join(parts))
    table.append({"Point": n, "N": round(N, 4), "E": round(E, 4), "Z": round(Z, dec_z),
                  "Пикет": pk, "Точка": short(name), "Файл": fname})
    stations.add(round(sta, 2))
    n += 1

st.divider()
m1, m2, m3, m4 = st.columns(4)
m1.metric("Пикети", len(stations))
m2.metric("Махнати повторения", len(dups))
m3.metric("Точки", len(table))
m4.metric("Пропуснати без Z", len(skipped))

if dups:
    st.warning("Махнати повторения: " + ", ".join(f"{p[6]} {short(p[2])} ({p[7]})" for p in dups))
for a, b in differ:
    st.error(f"{a[6]} {short(a[2])} е два пъти с РАЗЛИЧНИ стойности ({a[7]} / {b[7]}) — оставена е първата. Провери.")
if skipped:
    st.warning("Без Z (пропуснати): " + ", ".join(skipped))

txt = "\r\n".join(lines) + "\r\n"
name = "Tochki_PNEZD.txt" if with_desc else "Tochki_PNEZ.txt"
st.download_button("⬇ Свали txt за импорт", data=txt.encode("utf-8"), file_name=name,
                   mime="text/plain", type="primary")

st.dataframe(pd.DataFrame(table), hide_index=True, width="stretch",
             column_config={"N": st.column_config.NumberColumn(format="%.4f"),
                            "E": st.column_config.NumberColumn(format="%.4f")})

with st.expander("Как да ги вкарам в Civil 3D"):
    st.markdown(
        "1. **Insert → Points from File** (или командата `IMPORTPOINTS`).\n"
        "2. Формат: **PNEZ (comma delimited)** — ако си избрал запетая "
        "(с описание: **PNEZD (comma delimited)**; при интервал — *space delimited*).\n"
        "3. Избери свалените `.txt` и **OK**.\n\n"
        "Ако в чертежа вече има точки със същите номера, Civil пита какво да прави — "
        "смени „Първи номер“ тук."
    )
