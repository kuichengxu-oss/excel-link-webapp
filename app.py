import streamlit as st
import pandas as pd
from io import BytesIO
from collections import defaultdict

st.set_page_config(page_title="Excel 链接工具", layout="wide")


@st.cache_data(show_spinner=False)
def load_excel(file_bytes, sheet_name):
    return pd.read_excel(file_bytes, sheet_name=sheet_name)


def normalize_id(series: pd.Series) -> pd.Series:
    return (
        series.fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
    )


def to_time_seconds(series: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(series):
        return series.astype("int64") / 1e9

    s_num = pd.to_numeric(series, errors="coerce")
    if s_num.dropna().empty:
        return s_num

    median = s_num.dropna().median()
    if pd.isna(median):
        return s_num

    # Excel serial days are usually around 20,000 - 60,000
    if 20000 <= median <= 60000:
        return s_num * 86400

    # Likely epoch milliseconds
    if median > 1e12:
        return s_num / 1000

    return s_num


def match_exact(df1, df2):
    map1 = defaultdict(list)
    map2 = defaultdict(list)

    for idx in df1.index:
        key = (df1.at[idx, "_id_key"], df1.at[idx, "_time_key"])
        map1[key].append(idx)
    for idx in df2.index:
        key = (df2.at[idx, "_id_key"], df2.at[idx, "_time_key"])
        map2[key].append(idx)

    matches = []
    unmatched1 = set(df1.index)
    unmatched2 = set(df2.index)

    for key, list1 in map1.items():
        list2 = map2.get(key)
        if not list2:
            continue
        pair_count = min(len(list1), len(list2))
        for i in range(pair_count):
            idx1 = list1[i]
            idx2 = list2[i]
            matches.append((idx1, idx2))
            unmatched1.discard(idx1)
            unmatched2.discard(idx2)

    matches.sort(key=lambda x: x[0])
    return matches, unmatched1, unmatched2


def match_fuzzy(df1, df2, unmatched1, unmatched2, tolerance_seconds):
    by_id1 = defaultdict(list)
    by_id2 = defaultdict(list)

    for idx in unmatched1:
        t1 = df1.at[idx, "_time_key"]
        if pd.notna(t1):
            by_id1[df1.at[idx, "_id_key"]].append(idx)
    for idx in unmatched2:
        t2 = df2.at[idx, "_time_key"]
        if pd.notna(t2):
            by_id2[df2.at[idx, "_id_key"]].append(idx)

    matches = []

    for id_key, list1 in by_id1.items():
        list2 = by_id2.get(id_key)
        if not list2:
            continue

        list1 = sorted(list1, key=lambda i: df1.at[i, "_time_key"])
        list2 = sorted(list2, key=lambda i: df2.at[i, "_time_key"])

        i = 0
        j = 0
        while i < len(list1) and j < len(list2):
            t1 = df1.at[list1[i], "_time_key"]
            t2 = df2.at[list2[j], "_time_key"]
            if pd.isna(t1) or pd.isna(t2):
                break

            diff = t1 - t2
            if abs(diff) <= tolerance_seconds:
                idx1 = list1[i]
                idx2 = list2[j]
                matches.append((idx1, idx2))
                unmatched1.discard(idx1)
                unmatched2.discard(idx2)
                i += 1
                j += 1
            elif t1 < t2 - tolerance_seconds:
                i += 1
            else:
                j += 1

    matches.sort(key=lambda x: x[0])
    return matches, unmatched1, unmatched2


def build_output(df1, df2, matches_exact, matches_fuzzy, unmatched1, unmatched2):
    left_cols = [c for c in df1.columns if not c.startswith("_")]
    right_cols = [c for c in df2.columns if not c.startswith("_")]

    left_set = set(left_cols)
    rename_map = {col: f"{col}_s2" for col in right_cols if col in left_set}
    right_cols_out = [rename_map.get(col, col) for col in right_cols]

    rows = []

    for idx1, idx2 in matches_exact:
        row = {"match_type": "exact"}
        row.update(df1.loc[idx1, left_cols].to_dict())
        row.update({rename_map.get(c, c): df2.at[idx2, c] for c in right_cols})
        rows.append(row)

    for idx1, idx2 in matches_fuzzy:
        row = {"match_type": "fuzzy"}
        row.update(df1.loc[idx1, left_cols].to_dict())
        row.update({rename_map.get(c, c): df2.at[idx2, c] for c in right_cols})
        rows.append(row)

    for idx1 in sorted(unmatched1):
        row = {"match_type": "s1_only"}
        row.update({c: pd.NA for c in left_cols + right_cols_out})
        row.update(df1.loc[idx1, left_cols].to_dict())
        rows.append(row)

    for idx2 in sorted(unmatched2):
        row = {"match_type": "s2_only"}
        row.update({c: pd.NA for c in left_cols + right_cols_out})
        row.update({rename_map.get(c, c): df2.at[idx2, c] for c in right_cols})
        rows.append(row)

    out = pd.DataFrame(rows, columns=["match_type"] + left_cols + right_cols_out)
    return out


def guess_index(cols, keywords):
    for i, c in enumerate(cols):
        for kw in keywords:
            if kw in str(c).lower():
                return i
    return 0


st.title("Excel 链接工具")

mode = st.radio("选择上传方式", ["一份 Excel（两张 Sheet）", "两份 Excel（各一张 Sheet）"], horizontal=True)

left_df = None
right_df = None

if mode == "一份 Excel（两张 Sheet）":
    file1 = st.file_uploader("上传 Excel 文件", type=["xlsx"])  # noqa: E501
    if file1:
        xl = pd.ExcelFile(file1)
        if len(xl.sheet_names) < 2:
            st.error("该文件只有一个 Sheet，请上传包含两张 Sheet 的文件或切换到两份 Excel 模式。")
        else:
            sheet_left = st.selectbox("左表 Sheet", xl.sheet_names, index=0)
            sheet_right = st.selectbox("右表 Sheet", xl.sheet_names, index=1)
            left_df = load_excel(file1, sheet_left)
            right_df = load_excel(file1, sheet_right)
else:
    file_left = st.file_uploader("上传左表 Excel", type=["xlsx"], key="left")
    file_right = st.file_uploader("上传右表 Excel", type=["xlsx"], key="right")
    if file_left:
        xl_left = pd.ExcelFile(file_left)
        sheet_left = st.selectbox("左表 Sheet", xl_left.sheet_names, index=0, key="left_sheet")
        left_df = load_excel(file_left, sheet_left)
    if file_right:
        xl_right = pd.ExcelFile(file_right)
        sheet_right = st.selectbox("右表 Sheet", xl_right.sheet_names, index=0, key="right_sheet")
        right_df = load_excel(file_right, sheet_right)

if left_df is not None and right_df is not None:
    st.subheader("选择链接键")
    col_left, col_right = st.columns(2)

    with col_left:
        st.caption("左表")
        left_cols = list(left_df.columns)
        id_left = st.selectbox(
            "用户唯一标识列",
            left_cols,
            index=guess_index(left_cols, ["idfv", "id", "user"]),
            key="id_left",
        )
        time_left = st.selectbox(
            "时间列",
            left_cols,
            index=guess_index(left_cols, ["time", "timestamp", "install"]),
            key="time_left",
        )

    with col_right:
        st.caption("右表")
        right_cols = list(right_df.columns)
        id_right = st.selectbox(
            "用户唯一标识列",
            right_cols,
            index=guess_index(right_cols, ["idfv", "id", "user"]),
            key="id_right",
        )
        time_right = st.selectbox(
            "时间列",
            right_cols,
            index=guess_index(right_cols, ["time", "timestamp", "install"]),
            key="time_right",
        )

    tolerance_seconds = st.number_input("模糊匹配秒数", min_value=0, value=3, step=1)

    if st.button("运行", type="primary"):
        df1 = left_df.copy()
        df2 = right_df.copy()

        df1["_id_key"] = normalize_id(df1[id_left])
        df2["_id_key"] = normalize_id(df2[id_right])
        df1["_time_key"] = to_time_seconds(df1[time_left])
        df2["_time_key"] = to_time_seconds(df2[time_right])

        matches_exact, unmatched1, unmatched2 = match_exact(df1, df2)
        matches_fuzzy, unmatched1, unmatched2 = match_fuzzy(
            df1, df2, unmatched1, unmatched2, tolerance_seconds
        )

        out = build_output(df1, df2, matches_exact, matches_fuzzy, unmatched1, unmatched2)

        st.session_state["result_df"] = out
        st.session_state["stats"] = {
            "exact": len(matches_exact),
            "fuzzy": len(matches_fuzzy),
            "unmatched_left": len(unmatched1),
            "unmatched_right": len(unmatched2),
        }

if "result_df" in st.session_state:
    st.subheader("结果")
    stats = st.session_state["stats"]
    st.write(
        f"精确匹配：{stats['exact']}  |  模糊匹配：{stats['fuzzy']}  |  左表未匹配：{stats['unmatched_left']}  |  右表未匹配：{stats['unmatched_right']}"
    )

    st.dataframe(st.session_state["result_df"].head(50), use_container_width=True)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        st.session_state["result_df"].to_excel(writer, index=False, sheet_name="Linked")
    output.seek(0)

    st.download_button(
        label="下载结果 Excel",
        data=output,
        file_name="链接结果.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
