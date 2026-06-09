import csv
import io
import urllib.request

import pandas as pd
import streamlit as st

NATIONAL_CATALOG_URL = "https://raw.githubusercontent.com/chenbjin/schoolCard/master/data/sch_gov.csv"
ZJZS_2025_FIRST_XLS_URL = "https://www.zjzs.net/attach/0/c4110ef9c01a4b6ba1e231c2b5d2462f.xls"
ZJZS_2025_SECOND_XLS_URL = "https://www.zjzs.net/attach/0/ba3d7d5ee3814ed0b2b926715a9d09f8.xls"

SCHOOL_DATA = [
    {"院校代码": "10857", "院校名称": "金华职业技术大学", "专业名称": "临床医学", "2025位次": 148000, "2025分数": 546, "选科要求": "物理+化学+生物", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10857", "院校名称": "金华职业技术大学", "专业名称": "护理", "2025位次": 160000, "2025分数": 536, "选科要求": "化学+生物", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10857", "院校名称": "金华职业技术大学", "专业名称": "学前教育", "2025位次": 155000, "2025分数": 540, "选科要求": "不限", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12038", "院校名称": "杭州职业技术学院", "专业名称": "数控技术", "2025位次": 172000, "2025分数": 528, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12038", "院校名称": "杭州职业技术学院", "专业名称": "物联网应用技术", "2025位次": 186000, "2025分数": 517, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14496", "院校名称": "杭州科技职业技术学院", "专业名称": "学前教育", "2025位次": 182000, "2025分数": 520, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14496", "院校名称": "杭州科技职业技术学院", "专业名称": "建筑室内设计", "2025位次": 236000, "2025分数": 474, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10860", "院校名称": "浙江交通职业技术学院", "专业名称": "航海技术", "2025位次": 178000, "2025分数": 522, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10860", "院校名称": "浙江交通职业技术学院", "专业名称": "道路与桥梁工程技术", "2025位次": 188000, "2025分数": 515, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12037", "院校名称": "浙江金融职业学院", "专业名称": "金融服务与管理", "2025位次": 185000, "2025分数": 518, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12037", "院校名称": "浙江金融职业学院", "专业名称": "大数据与会计", "2025位次": 190000, "2025分数": 513, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12039", "院校名称": "浙江经贸职业技术学院", "专业名称": "电子商务", "2025位次": 195000, "2025分数": 510, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12039", "院校名称": "浙江经贸职业技术学院", "专业名称": "国际经济与贸易", "2025位次": 204000, "2025分数": 502, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12040", "院校名称": "浙江商业职业技术学院", "专业名称": "烹饪工艺与营养", "2025位次": 206000, "2025分数": 500, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12041", "院校名称": "浙江旅游职业学院", "专业名称": "旅游管理", "2025位次": 205000, "2025分数": 500, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12041", "院校名称": "浙江旅游职业学院", "专业名称": "酒店管理与数字化运营", "2025位次": 212000, "2025分数": 494, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10862", "院校名称": "浙江机电职业技术大学", "专业名称": "机械制造及自动化", "2025位次": 175000, "2025分数": 526, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10865", "院校名称": "浙江建设职业技术学院", "专业名称": "建筑工程技术", "2025位次": 240000, "2025分数": 470, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13742", "院校名称": "浙江电力职业技术学院", "专业名称": "供用电技术", "2025位次": 202000, "2025分数": 504, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14493", "院校名称": "浙江特殊教育职业学院", "专业名称": "康复治疗技术", "2025位次": 268000, "2025分数": 440, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14492", "院校名称": "浙江体育职业技术学院", "专业名称": "运动训练", "2025位次": 325000, "2025分数": 380, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13111", "院校名称": "浙江育英职业技术学院", "专业名称": "空中乘务", "2025位次": 320000, "2025分数": 385, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "14495", "院校名称": "浙江长征职业技术学院", "专业名称": "软件技术", "2025位次": 310000, "2025分数": 395, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12887", "院校名称": "浙江同济科技职业学院", "专业名称": "水利工程", "2025位次": 225000, "2025分数": 485, "选科要求": "物理+化学", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12888", "院校名称": "浙江经济职业技术学院", "专业名称": "现代物流管理", "2025位次": 198000, "2025分数": 508, "选科要求": "不限", "层次": "专科", "城市": "杭州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10858", "院校名称": "宁波职业技术学院", "专业名称": "应用化工技术", "2025位次": 168000, "2025分数": 530, "选科要求": "化学", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12878", "院校名称": "浙江工商职业技术学院", "专业名称": "电子商务", "2025位次": 205000, "2025分数": 500, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12879", "院校名称": "浙江纺织服装职业技术学院", "专业名称": "服装设计与工艺", "2025位次": 223000, "2025分数": 486, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12880", "院校名称": "宁波城市职业技术学院", "专业名称": "园艺技术", "2025位次": 235000, "2025分数": 475, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12881", "院校名称": "宁波卫生职业技术学院", "专业名称": "护理", "2025位次": 212000, "2025分数": 494, "选科要求": "化学+生物", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13323", "院校名称": "宁波幼儿师范高等专科学校", "专业名称": "学前教育", "2025位次": 208000, "2025分数": 498, "选科要求": "不限", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12886", "院校名称": "浙江医药高等专科学校", "专业名称": "药学", "2025位次": 238000, "2025分数": 472, "选科要求": "化学", "层次": "专科", "城市": "宁波", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10861", "院校名称": "温州职业技术学院", "专业名称": "机械制造与自动化", "2025位次": 190000, "2025分数": 514, "选科要求": "物理+化学", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10861", "院校名称": "温州职业技术学院", "专业名称": "服装设计与工艺", "2025位次": 210000, "2025分数": 496, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "10866", "院校名称": "浙江工贸职业技术学院", "专业名称": "眼视光技术", "2025位次": 185000, "2025分数": 518, "选科要求": "物理+化学", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14491", "院校名称": "温州科技职业学院", "专业名称": "动物医学", "2025位次": 245000, "2025分数": 465, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14490", "院校名称": "浙江安防职业技术学院", "专业名称": "无人机应用技术", "2025位次": 298000, "2025分数": 408, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14494", "院校名称": "浙江东方职业技术学院", "专业名称": "智慧康养服务与管理", "2025位次": 335000, "2025分数": 370, "选科要求": "不限", "层次": "专科", "城市": "温州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12872", "院校名称": "嘉兴职业技术学院", "专业名称": "现代农业技术", "2025位次": 285000, "2025分数": 422, "选科要求": "不限", "层次": "专科", "城市": "嘉兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12875", "院校名称": "湖州职业技术学院", "专业名称": "建筑装饰工程技术", "2025位次": 275000, "2025分数": 432, "选科要求": "不限", "层次": "专科", "城市": "湖州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12882", "院校名称": "浙江宇翔职业技术学院", "专业名称": "护理", "2025位次": 318000, "2025分数": 388, "选科要求": "不限", "层次": "专科", "城市": "湖州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12871", "院校名称": "浙江工业职业技术学院", "专业名称": "电气自动化技术", "2025位次": 235000, "2025分数": 475, "选科要求": "物理+化学", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12883", "院校名称": "浙江农业商贸职业学院", "专业名称": "电子商务", "2025位次": 252000, "2025分数": 460, "选科要求": "不限", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14210", "院校名称": "浙江邮电职业技术学院", "专业名称": "现代通信技术", "2025位次": 290000, "2025分数": 415, "选科要求": "物理+化学", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "14211", "院校名称": "绍兴职业技术学院", "专业名称": "计算机应用技术", "2025位次": 288000, "2025分数": 418, "选科要求": "不限", "层次": "专科", "城市": "绍兴", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12874", "院校名称": "义乌工商职业技术学院", "专业名称": "跨境电子商务", "2025位次": 215000, "2025分数": 492, "选科要求": "不限", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12889", "院校名称": "浙江横店影视职业学院", "专业名称": "影视表演", "2025位次": 328000, "2025分数": 378, "选科要求": "不限", "层次": "专科", "城市": "金华", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "12876", "院校名称": "衢州职业技术学院", "专业名称": "针灸推拿", "2025位次": 230000, "2025分数": 480, "选科要求": "不限", "层次": "专科", "城市": "衢州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13024", "院校名称": "浙江舟山群岛新区旅游健康职业学院", "专业名称": "护理", "2025位次": 255000, "2025分数": 458, "选科要求": "不限", "层次": "专科", "城市": "舟山", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12884", "院校名称": "浙江国际海运职业技术学院", "专业名称": "航海技术", "2025位次": 238000, "2025分数": 472, "选科要求": "物理+化学", "层次": "专科", "城市": "舟山", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12877", "院校名称": "台州职业技术学院", "专业名称": "模具设计与制造", "2025位次": 260000, "2025分数": 448, "选科要求": "物理+化学", "层次": "专科", "城市": "台州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "13022", "院校名称": "台州科技职业学院", "专业名称": "园艺技术", "2025位次": 305000, "2025分数": 400, "选科要求": "不限", "层次": "专科", "城市": "台州", "省份": "浙江", "办学性质": "公办"},
    {"院校代码": "12885", "院校名称": "浙江汽车职业技术学院", "专业名称": "新能源汽车技术", "2025位次": 315000, "2025分数": 390, "选科要求": "不限", "层次": "专科", "城市": "台州", "省份": "浙江", "办学性质": "民办"},
    {"院校代码": "13023", "院校名称": "丽水职业技术学院", "专业名称": "林业技术", "2025位次": 315000, "2025分数": 390, "选科要求": "不限", "层次": "专科", "城市": "丽水", "省份": "浙江", "办学性质": "公办"},
]


def check_subject_requirement(requirement, selected):
    if requirement == "不限":
        return True
    needed = requirement.split("+")
    return all(item in selected for item in needed)


def get_risk_level(school_rank, user_rank):
    if school_rank < user_rank * 0.92:
        return "冲"
    if school_rank <= user_rank * 1.08:
        return "稳"
    return "保"


@st.cache_data(show_spinner=False)
def load_national_catalog_df():
    try:
        with urllib.request.urlopen(NATIONAL_CATALOG_URL, timeout=15) as resp:
            text = resp.read().decode("utf-8", errors="replace")
        lines = text.splitlines()
        header_idx = None
        for i, line in enumerate(lines):
            if line.startswith("序号,学校名称,"):
                header_idx = i
                break
        if header_idx is None:
            raise ValueError("未找到全国学校名录表头")
        reader = csv.DictReader(io.StringIO("\n".join(lines[header_idx:])))
        rows = []
        for rec in reader:
            name = (rec.get("学校名称") or "").strip()
            level = (rec.get("办学层次") or "").strip()
            location = (rec.get("所在地") or "").strip()
            if not name:
                continue
            if level not in ("本科", "专科"):
                continue
            rows.append(
                {
                    "院校代码": str(rec.get("序号") or ""),
                    "院校名称": name,
                    "层次": level,
                    "省份": location or "未知",
                    "城市": location or "未知",
                }
            )
        return pd.DataFrame(rows), None
    except Exception as exc:
        return pd.DataFrame(), str(exc)


@st.cache_data(show_spinner=False)
def load_zj_2025_min_maps():
    try:
        all_frames = []
        for url in [ZJZS_2025_FIRST_XLS_URL, ZJZS_2025_SECOND_XLS_URL]:
            raw = urllib.request.urlopen(url, timeout=25).read()
            df = pd.read_excel(io.BytesIO(raw), engine="xlrd", usecols=["学校名称", "分数线", "位次"])
            all_frames.append(df)
        df_all = pd.concat(all_frames, ignore_index=True)

        df_all["学校名称"] = df_all["学校名称"].astype(str).str.strip()
        df_all["分数线"] = pd.to_numeric(df_all["分数线"], errors="coerce")
        df_all["位次"] = pd.to_numeric(df_all["位次"], errors="coerce")
        df_all = df_all.dropna(subset=["学校名称", "分数线"])
        df_all = df_all[df_all["学校名称"] != ""]

        idx = df_all.groupby("学校名称")["分数线"].idxmin()
        df_min = df_all.loc[idx].copy()

        min_score = {}
        min_rank = {}
        for _, rec in df_min.iterrows():
            name = rec["学校名称"]
            score = rec["分数线"]
            rank_val = rec["位次"]
            if pd.isna(score):
                continue
            min_score[name] = int(score)
            min_rank[name] = int(rank_val) if pd.notna(rank_val) else None

        return min_score, min_rank, None
    except Exception as exc:
        return {}, {}, str(exc)


def build_df(mode: str, only_zj: bool):
    zj_min_score, zj_min_rank, zj_error = load_zj_2025_min_maps()
    zj_df = pd.DataFrame(SCHOOL_DATA)
    if mode == "all":
        nat_df, nat_error = load_national_catalog_df()
        if nat_df.empty:
            return pd.DataFrame(), zj_min_score, zj_min_rank, nat_error or zj_error
        df = nat_df.copy()
        df["2025在浙最低分"] = df["院校名称"].map(zj_min_score)
        df["2025在浙最低位次"] = df["院校名称"].map(zj_min_rank)
        if only_zj:
            df = df[df["2025在浙最低分"].notna()].copy()
        return df, zj_min_score, zj_min_rank, nat_error or zj_error

    df = zj_df.copy()
    df["2025在浙最低分"] = df["院校名称"].map(zj_min_score)
    df["2025在浙最低位次"] = df["院校名称"].map(zj_min_rank)
    return df, zj_min_score, zj_min_rank, zj_error


def main():
    st.set_page_config(page_title="GK 志愿查询", layout="wide")

    mode = st.sidebar.selectbox("数据范围", ["浙江招生数据(含分数位次)", "全国学校名录(仅学校层次)"])
    mode_key = "all" if "全国学校名录" in mode else "zj"
    level = st.sidebar.selectbox("层次", ["全部", "本科", "专科"])
    only_zj = st.sidebar.selectbox("仅显示在浙有数据", ["是", "否"], index=0 if mode_key == "all" else 1) == "是"
    risk = st.sidebar.selectbox("梯度", ["全部", "冲", "稳", "保"])

    user_score = st.sidebar.number_input("文化分", min_value=0, max_value=750, value=500, step=1)
    user_rank = st.sidebar.number_input("全省位次", min_value=1, value=200000, step=1)
    min_score = st.sidebar.number_input("最低分", min_value=0, max_value=750, value=360, step=1)

    keyword = st.sidebar.text_input("关键词", value="")
    nature = st.sidebar.selectbox("办学性质", ["全部", "公办", "民办", "未知"])

    subjects_all = ["物理", "化学", "生物", "政治", "历史", "地理", "技术"]
    selected_subjects = st.sidebar.multiselect("选考科目", subjects_all, default=["物理", "化学", "技术"])
    only_match = st.sidebar.selectbox("仅看选科匹配", ["否", "是"]) == "是"

    df, zj_min_score, zj_min_rank, load_error = build_df(mode_key, only_zj if mode_key == "all" else False)
    if load_error:
        st.warning(f"数据加载提示：{load_error}")

    if df.empty:
        st.info("暂无数据可展示。")
        return

    if "城市" not in df.columns:
        df["城市"] = "未知"
    cities = ["全部"] + sorted({str(x) for x in df["城市"].fillna("未知").unique().tolist()})
    city = st.sidebar.selectbox("城市", cities)

    score_series = df["2025在浙最低分"] if mode_key == "all" else df.get("2025分数")
    rank_series = df["2025在浙最低位次"] if mode_key == "all" else df.get("2025位次")

    mask = pd.Series(True, index=df.index)

    if keyword:
        kw = keyword.strip()
        name_series = df["院校名称"].fillna("").astype(str)
        major_series = df["专业名称"].fillna("").astype(str) if "专业名称" in df.columns else pd.Series("", index=df.index)
        city_series = df["城市"].fillna("").astype(str)
        mask &= name_series.str.contains(kw, na=False) | major_series.str.contains(kw, na=False) | city_series.str.contains(kw, na=False)

    if level != "全部" and "层次" in df.columns:
        mask &= df["层次"].fillna("未知").astype(str) == level

    if city != "全部":
        mask &= df["城市"].fillna("未知").astype(str) == city

    if nature != "全部":
        if "办学性质" in df.columns:
            mask &= df["办学性质"].fillna("未知").astype(str) == nature
        else:
            mask &= False

    if min_score and score_series is not None:
        mask &= score_series.isna() | (pd.to_numeric(score_series, errors="coerce") >= float(min_score))

    if risk != "全部" and rank_series is not None:
        r = pd.to_numeric(rank_series, errors="coerce")
        user_rank_int = int(user_rank)
        mask_risk = r.notna() & (
            ((r < user_rank_int * 0.92) & (risk == "冲"))
            | ((r >= user_rank_int * 0.92) & (r <= user_rank_int * 1.08) & (risk == "稳"))
            | ((r > user_rank_int * 1.08) & (risk == "保"))
        )
        mask &= mask_risk

    if only_match and mode_key != "all":
        req_series = df.get("选科要求", pd.Series("不限", index=df.index)).fillna("不限").astype(str)
        match_series = req_series.apply(lambda req: check_subject_requirement(req, selected_subjects))
        mask &= match_series

    df_filtered = df.loc[mask]
    score_filtered = score_series.loc[mask] if score_series is not None else None
    rank_filtered = rank_series.loc[mask] if rank_series is not None else None

    view_df = df_filtered.copy()

    if mode_key == "all":
        view_df["专业名称"] = "（院校）"
        view_df["办学性质"] = "未知"
        view_df["选科要求"] = "不限"
        view_df["2025分数"] = view_df["2025在浙最低分"]
        view_df["2025位次"] = view_df["2025在浙最低位次"]
        score_filtered = view_df["2025分数"]
        rank_filtered = view_df["2025位次"]

    view_df["城市"] = view_df.get("城市", "未知").fillna("未知").astype(str)
    view_df["省份"] = view_df.get("省份", "未知").fillna("未知").astype(str)
    view_df["办学性质"] = view_df.get("办学性质", "未知").fillna("未知").astype(str)
    view_df["层次"] = view_df.get("层次", "未知").fillna("未知").astype(str)
    view_df["选科要求"] = view_df.get("选科要求", "不限").fillna("不限").astype(str)

    if mode_key == "all":
        view_df["匹配"] = True
    else:
        view_df["匹配"] = view_df["选科要求"].apply(lambda req: check_subject_requirement(req, selected_subjects))

    r = pd.to_numeric(rank_filtered, errors="coerce") if rank_filtered is not None else pd.Series(pd.NA, index=view_df.index)
    user_rank_int = int(user_rank)
    view_df["梯度"] = pd.Series("未知", index=view_df.index)
    view_df.loc[r.notna() & (r < user_rank_int * 0.92), "梯度"] = "冲"
    view_df.loc[r.notna() & (r >= user_rank_int * 0.92) & (r <= user_rank_int * 1.08), "梯度"] = "稳"
    view_df.loc[r.notna() & (r > user_rank_int * 1.08), "梯度"] = "保"

    s = pd.to_numeric(score_filtered, errors="coerce") if score_filtered is not None else pd.Series(pd.NA, index=view_df.index)
    view_df["分数差"] = s.apply(lambda x: int(x) - int(user_score) if pd.notna(x) else pd.NA)
    view_df["位次差"] = r.apply(lambda x: int(x) - int(user_rank) if pd.notna(x) else pd.NA)

    view_df = view_df.sort_values(by=["2025位次"], na_position="last")
    view_df = view_df.reset_index(drop=True)

    school_count = view_df["院校名称"].nunique()
    record_count = len(view_df)

    st.title("全国本专科院校查询（Streamlit 版）")
    if mode_key == "all":
        st.caption("全国学校名录模式：2025分数/位次/梯度来自浙江省教育考试院发布的 2025 普通类平行投档分数线（按学校取最低分）。")

    c1, c2, c3 = st.columns(3)
    c1.metric("学校数", int(school_count))
    c2.metric("记录数", int(record_count))
    c3.metric("当前模式", "全国名录" if mode_key == "all" else "浙江招生")

    view_df["匹配"] = view_df["匹配"].apply(lambda x: "✅" if bool(x) else "❌")
    cols = [
        "梯度",
        "匹配",
        "院校名称",
        "专业名称",
        "层次",
        "办学性质",
        "省份",
        "城市",
        "选科要求",
        "2025分数",
        "2025位次",
        "2025在浙最低分",
        "2025在浙最低位次",
        "分数差",
        "位次差",
    ]
    cols = [c for c in cols if c in view_df.columns]
    st.dataframe(view_df[cols], use_container_width=True, hide_index=True)

    csv_bytes = view_df[cols].to_csv(index=False).encode("utf-8-sig")
    st.download_button("下载结果 CSV", data=csv_bytes, file_name="gk_results.csv", mime="text/csv")


main()
