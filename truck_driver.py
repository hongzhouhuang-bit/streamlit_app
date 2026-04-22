import io
from pathlib import Path
from typing import Dict, Optional, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st


st.set_page_config(
    page_title="大型車休息調査 可視化アプリ",
    layout="wide",
)

# 実際の都道府県名を抽出するための候補一覧
PREFECTURES = [
    "北海道", "青森県", "岩手県", "宮城県", "秋田県", "山形県", "福島県",
    "茨城県", "栃木県", "群馬県", "埼玉県", "千葉県", "東京都", "神奈川県",
    "新潟県", "富山県", "石川県", "福井県", "山梨県", "長野県",
    "岐阜県", "静岡県", "愛知県", "三重県",
    "滋賀県", "京都府", "大阪府", "兵庫県", "奈良県", "和歌山県",
    "鳥取県", "島根県", "岡山県", "広島県", "山口県",
    "徳島県", "香川県", "愛媛県", "高知県",
    "福岡県", "佐賀県", "長崎県", "熊本県", "大分県", "宮崎県", "鹿児島県",
    "沖縄県",
]

IGNORE_SHEETS = {"ﾗﾍﾞﾙ対応表", "ＧＴ表", "GT表"}
LOCAL_CANDIDATE_FILES = {
    "荷主と元請け": [
        "shipper_prime.xlsx",
        "【ローデータ・GT表】2602_大型車休息調査【荷主と元請】.xlsx",
    ],
    "実運送事業者": [
        "carrier.xlsx",
        "【ローデータ・GT表】2602_大型車休息調査【実運送事業者】.xlsx",
    ],
}


def normalize_source_for_cache(source):
    """StreamlitのUploadedFileを、キャッシュしやすい bytes / path に変換する。"""
    if source is None:
        return None
    if hasattr(source, "getvalue"):
        return source.getvalue()
    return source


def read_excel_source(source):
    """アップロードファイル / ローカルパス / bytes のどれでも読める形に統一する。"""
    if source is None:
        raise ValueError("Excelソースが指定されていません。")

    if isinstance(source, bytes):
        return io.BytesIO(source)

    if hasattr(source, "read"):
        data = source.read()
        return io.BytesIO(data)

    return source


@st.cache_data(show_spinner=False)
def get_excel_sheet_names(source) -> list:
    excel_obj = read_excel_source(source)
    xls = pd.ExcelFile(excel_obj)
    return xls.sheet_names


@st.cache_data(show_spinner=False)
def read_sheet(source, sheet_name: str, **kwargs) -> pd.DataFrame:
    excel_obj = read_excel_source(source)
    return pd.read_excel(excel_obj, sheet_name=sheet_name, **kwargs)


@st.cache_data(show_spinner=False)
def build_label_metadata(source) -> Dict[str, Dict[str, object]]:
    """
    ﾗﾍﾞﾙ対応表から、各変数の質問文とカテゴリ対応を辞書化する。
    """
    raw = read_sheet(source, "ﾗﾍﾞﾙ対応表", header=None)
    header = raw.iloc[0].fillna("").tolist()
    df = raw.iloc[1:].copy()
    df.columns = header

    # よく使う列名を安全に参照できるように整形
    df.columns = [str(col).replace("\n", "").replace("_x000D_", "").strip() for col in df.columns]

    label_col = next((c for c in df.columns if c == "ラベル"), None)
    question_col = next((c for c in df.columns if "質問文" in c), None)
    cat_no_col = next((c for c in df.columns if "カテゴリ" in c and "no" in c.lower()), None)
    cat_label_col = None
    for col in df.columns[::-1]:
        if "カテゴリ" in col and col != cat_no_col:
            cat_label_col = col
            break

    if not label_col:
        return {}

    df[label_col] = df[label_col].ffill()
    if question_col:
        df[question_col] = df[question_col].ffill()

    metadata: Dict[str, Dict[str, object]] = {}
    for label, group in df.groupby(label_col, dropna=True):
        label = str(label).strip()
        if not label or label == "nan":
            continue

        question = ""
        if question_col and question_col in group.columns:
            first_question = group[question_col].dropna()
            if not first_question.empty:
                question = str(first_question.iloc[0]).strip()

        categories = {}
        if cat_no_col and cat_label_col:
            for _, row in group[[cat_no_col, cat_label_col]].dropna(how="all").iterrows():
                raw_key = row.get(cat_no_col)
                raw_val = row.get(cat_label_col)
                if pd.notna(raw_key) and pd.notna(raw_val):
                    key = normalize_code(raw_key)
                    categories[key] = str(raw_val).strip()

        metadata[label] = {
            "question": question,
            "categories": categories,
        }

    return metadata


def normalize_code(value) -> str:
    """カテゴリコードを比較しやすい文字列にそろえる。"""
    if pd.isna(value):
        return ""

    try:
        num = float(value)
        if num.is_integer():
            return str(int(num))
    except Exception:
        pass

    return str(value).strip()


@st.cache_data(show_spinner=False)
def find_main_sheet(source) -> str:
    sheet_names = get_excel_sheet_names(source)
    for sheet in sheet_names:
        if sheet not in IGNORE_SHEETS:
            return sheet
    raise ValueError("メインデータのシートが見つかりません。")


@st.cache_data(show_spinner=False)
def load_main_data(source) -> pd.DataFrame:
    main_sheet = find_main_sheet(source)
    # 先頭行をヘッダーとして読み込み、要件に従って先頭5行だけ利用
    df = read_sheet(source, main_sheet, header=0)
    return df.head(5).copy()


def find_capital_variable(metadata: Dict[str, Dict[str, object]]) -> Optional[str]:
    for variable, info in metadata.items():
        question = str(info.get("question", ""))
        if "資本金" in question:
            return variable
    return None


def map_series_with_categories(series: pd.Series, categories: Dict[str, str]) -> pd.Series:
    if not categories:
        return series.astype(str)

    def _mapper(value):
        key = normalize_code(value)
        return categories.get(key, str(value) if pd.notna(value) else "不明")

    return series.apply(_mapper)


def extract_prefecture_from_text(text: str) -> Optional[str]:
    if not text:
        return None
    for prefecture in PREFECTURES:
        if prefecture in text:
            return prefecture
    return None


def derive_prefecture(row: pd.Series) -> str:
    """
    行内の文字列列を広く探索して、含まれている都道府県名を抽出する。
    見つからない場合は「不明」とする。
    """
    for value in row:
        if pd.isna(value):
            continue
        if isinstance(value, str):
            prefecture = extract_prefecture_from_text(value)
            if prefecture:
                return prefecture
    return "不明"


def prepare_dataset(source, division_name: str) -> pd.DataFrame:
    metadata = build_label_metadata(source)
    df = load_main_data(source)

    capital_var = find_capital_variable(metadata)
    capital_categories = metadata.get(capital_var, {}).get("categories", {}) if capital_var else {}

    if capital_var and capital_var in df.columns:
        df["資本金"] = map_series_with_categories(df[capital_var], capital_categories)
    else:
        df["資本金"] = "不明"

    df["都道府県"] = df.apply(derive_prefecture, axis=1)
    df["区分"] = division_name

    # 表示用の主要列を先頭に寄せる
    ordered_columns = ["区分", "都道府県", "資本金"] + [
        col for col in df.columns if col not in {"区分", "都道府県", "資本金"}
    ]
    return df[ordered_columns]


def build_dummy_dataset(division_name: str) -> pd.DataFrame:
    """ファイルが読めない場合のフォールバック用ダミーデータ。"""
    return pd.DataFrame(
        {
            "区分": [division_name] * 5,
            "都道府県": ["東京都", "大阪府", "愛知県", "福岡県", "北海道"],
            "資本金": [
                "１千万円以下",
                "１千万円超～５千万円以下",
                "５千万円超～１億円以下",
                "１億円超～３億円以下",
                "３億円超",
            ],
            "回答ID": [1, 2, 3, 4, 5],
        }
    )


def filter_dataframe(df: pd.DataFrame, prefectures: list, capitals: list) -> pd.DataFrame:
    filtered = df.copy()
    if prefectures:
        filtered = filtered[filtered["都道府県"].isin(prefectures)]
    if capitals:
        filtered = filtered[filtered["資本金"].isin(capitals)]
    return filtered


def create_count_chart(df: pd.DataFrame, target_col: str, title: str):
    counts = (
        df[target_col]
        .fillna("不明")
        .value_counts(dropna=False)
        .rename_axis(target_col)
        .reset_index(name="件数")
    )

    fig = px.bar(
        counts,
        x=target_col,
        y="件数",
        text="件数",
        title=title,
    )
    fig.update_traces(textposition="outside")
    fig.update_layout(
        xaxis_title=target_col,
        yaxis_title="件数",
        margin=dict(l=20, r=20, t=60, b=20),
    )
    return fig


def render_tab(tab_title: str, df: pd.DataFrame, filtered_df: pd.DataFrame):
    st.subheader(tab_title)
    st.caption("可視化にはメインデータの先頭5行のみを使用しています。")

    c1, c2, c3 = st.columns(3)
    c1.metric("対象件数", len(filtered_df))
    c2.metric("都道府県数", filtered_df["都道府県"].nunique())
    c3.metric("資本金区分数", filtered_df["資本金"].nunique())

    if filtered_df.empty:
        st.warning("選択した条件に一致するデータがありません。")
        return

    chart_col1, chart_col2 = st.columns(2)
    with chart_col1:
        st.plotly_chart(
            create_count_chart(filtered_df, "都道府県", f"{tab_title}：都道府県別件数"),
            use_container_width=True,
        )
    with chart_col2:
        st.plotly_chart(
            create_count_chart(filtered_df, "資本金", f"{tab_title}：資本金別件数"),
            use_container_width=True,
        )

    st.markdown("#### データプレビュー")
    st.dataframe(filtered_df, use_container_width=True)

    with st.expander("元データ（先頭5行）を確認"):
        st.dataframe(df, use_container_width=True)


def try_load_dataset(source, division_name: str) -> Tuple[pd.DataFrame, str]:
    try:
        return prepare_dataset(source, division_name), "excel"
    except Exception:
        return build_dummy_dataset(division_name), "dummy"


def find_local_file(filenames) -> Optional[str]:
    candidates = filenames if isinstance(filenames, list) else [filenames]
    for filename in candidates:
        path = Path(filename)
        if path.exists():
            return str(path)
    return None


def main():
    st.write("PR test")
    st.title("大型車休息調査 可視化アプリ")
    st.write(
        "2つのExcelファイルを読み込み、都道府県と資本金で絞り込みながら、"
        "アンケート回答の先頭5行をシンプルに可視化します。"
    )

    st.sidebar.header("データ入力")
    st.sidebar.caption("ローカル配置またはアップロードのどちらでも利用できます。")

    uploaded_shipper = st.sidebar.file_uploader(
        "荷主と元請けファイルをアップロード",
        type=["xlsx"],
        key="shipper_uploader",
    )
    uploaded_carrier = st.sidebar.file_uploader(
        "実運送事業者ファイルをアップロード",
        type=["xlsx"],
        key="carrier_uploader",
    )

    shipper_source = normalize_source_for_cache(uploaded_shipper) or find_local_file(
        LOCAL_CANDIDATE_FILES["荷主と元請け"]
    )
    carrier_source = normalize_source_for_cache(uploaded_carrier) or find_local_file(
        LOCAL_CANDIDATE_FILES["実運送事業者"]
    )

    shipper_df, shipper_mode = (
        try_load_dataset(shipper_source, "荷主と元請け")
        if shipper_source
        else (build_dummy_dataset("荷主と元請け"), "dummy")
    )
    carrier_df, carrier_mode = (
        try_load_dataset(carrier_source, "実運送事業者")
        if carrier_source
        else (build_dummy_dataset("実運送事業者"), "dummy")
    )

    if shipper_mode == "dummy" or carrier_mode == "dummy":
        st.info(
            "一部または全部のExcelファイルが読めなかったため、該当タブではダミーデータを表示しています。"
        )

    combined_df = pd.concat([shipper_df, carrier_df], ignore_index=True)
    prefecture_options = sorted(combined_df["都道府県"].dropna().unique().tolist())
    capital_options = sorted(combined_df["資本金"].dropna().unique().tolist())

    st.sidebar.header("共通フィルタ")
    selected_prefectures = st.sidebar.multiselect(
        "都道府県",
        options=prefecture_options,
        default=prefecture_options,
    )
    selected_capitals = st.sidebar.multiselect(
        "資本金",
        options=capital_options,
        default=capital_options,
    )

    filtered_shipper = filter_dataframe(shipper_df, selected_prefectures, selected_capitals)
    filtered_carrier = filter_dataframe(carrier_df, selected_prefectures, selected_capitals)

    tab1, tab2 = st.tabs(["荷主と元請け", "実運送事業者"])

    with tab1:
        render_tab("荷主と元請け", shipper_df, filtered_shipper)

    with tab2:
        render_tab("実運送事業者", carrier_df, filtered_carrier)

    st.markdown("---")
    st.markdown("### 実行方法")
    st.code("streamlit run app.py", language="bash")


if __name__ == "__main__":
    main()
