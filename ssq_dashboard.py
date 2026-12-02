import random
import re
import time
from collections import Counter
from pathlib import Path
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st

st.set_page_config(page_title="双色球历史数据分析看板", page_icon="🎱", layout="wide")

RED_COLS = [f"红球{i}" for i in range(1, 7)]
DEFAULT_FILE = "双色球历史开奖号码_2003_2026.xlsx"
CWL_API_URL = "https://www.cwl.gov.cn/cwl_admin/front/cwlkj/search/kjxx/findDrawNotice"
LOTTERY_500_URL = "https://datachart.500.com/ssq/history/newinc/history.php"


def fetch_from_500(latest_code=""):
    """备用数据源：从 500 彩票网一次性拉取历史开奖数据（单次请求，极速且不易触发 403）"""
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/128.0.0.0 Safari/537.36"
        ),
        "Referer": "https://datachart.500.com/ssq/history/history.shtml",
    }
    start_param = latest_code[-5:] if len(latest_code) >= 5 else "03001"
    params = {"start": start_param, "end": "99999"}

    resp = requests.get(LOTTERY_500_URL, params=params, headers=headers, timeout=20)
    resp.raise_for_status()
    resp.encoding = "gbk"
    html = resp.text

    rows = re.findall(r'<tr class="t_tr1">(.*?)</tr>', html, re.S)
    records = []
    for r in rows:
        tds = [re.sub(r"<.*?>", "", td).strip() for td in re.findall(r"<td.*?>(.*?)</td>", r, re.S)]
        if len(tds) < 16:
            continue
        raw_code = tds[0].replace(",", "").strip()
        if not raw_code.isdigit():
            continue
        code = ("20" + raw_code) if len(raw_code) == 5 else raw_code
        if latest_code and code <= latest_code:
            continue

        reds = [tds[i].zfill(2) for i in range(1, 7)]
        blue = tds[7].zfill(2)
        records.append(
            {
                "期号": code,
                "开奖日期": tds[15],
                "红球1": reds[0],
                "红球2": reds[1],
                "红球3": reds[2],
                "红球4": reds[3],
                "红球5": reds[4],
                "红球6": reds[5],
                "蓝球": blue,
                "红球完整": ",".join(reds),
                "一等奖注数": tds[10].replace(",", ""),
                "一等奖单注奖金(元)": tds[11].replace(",", ""),
                "总销售额(元)": tds[14].replace(",", ""),
                "奖池滚存(元)": tds[9].replace(",", ""),
            }
        )
    return records


def fetch_from_cwl(latest_code="", cookie_str=""):
    """主数据源：中国福利彩票官网接口"""
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/128.0.0.0 Safari/537.36"
        ),
        "Referer": "https://www.cwl.gov.cn/ygkj/wqkjgg/ssq/",
        "Accept": "application/json, text/javascript, */*; q=0.01",
    }
    if cookie_str.strip():
        headers["Cookie"] = cookie_str.strip()

    session = requests.Session()
    session.headers.update(headers)

    new_records = []
    page_no = 1
    page_size = 30 if latest_code else 100
    reached_existing = False

    while True:
        params = {
            "name": "ssq",
            "issueCount": "",
            "issueStart": "",
            "issueEnd": "",
            "dayStart": "",
            "dayEnd": "",
            "pageNo": page_no,
            "pageSize": page_size,
            "week": "",
            "systemType": "PC",
        }
        resp = session.get(CWL_API_URL, params=params, timeout=15)
        resp.raise_for_status()
        data = resp.json()

        results = data.get("result", [])
        if not results:
            break

        for item in results:
            code = str(item.get("code", "")).strip()
            if latest_code and code <= latest_code:
                reached_existing = True
                break

            red_balls = (item.get("red", "").split(",") + [""] * 6)[:6]
            first_prize_num, first_prize_money = "", ""
            for grade in item.get("prizegrades", []):
                if grade.get("type") == 1:
                    first_prize_num = grade.get("typenum", "")
                    first_prize_money = grade.get("typemoney", "")
                    break

            new_records.append(
                {
                    "期号": code,
                    "开奖日期": item.get("date", "").split("(")[0],
                    "红球1": red_balls[0],
                    "红球2": red_balls[1],
                    "红球3": red_balls[2],
                    "红球4": red_balls[3],
                    "红球5": red_balls[4],
                    "红球6": red_balls[5],
                    "蓝球": item.get("blue", ""),
                    "红球完整": item.get("red", ""),
                    "一等奖注数": first_prize_num,
                    "一等奖单注奖金(元)": first_prize_money,
                    "总销售额(元)": item.get("sales", ""),
                    "奖池滚存(元)": item.get("poolmoney", ""),
                }
            )

        total_pages = data.get("pageNum", 1)
        if reached_existing or page_no >= total_pages:
            break

        page_no += 1
        time.sleep(0.5)

    return new_records


def fetch_incremental_ssq(file_path=DEFAULT_FILE, cookie_str=""):
    """双数据源自动切换抓取：优先 500 彩票网（云端稳定），失败自动回退福彩官网"""
    existing_df = None
    latest_code = ""

    if Path(file_path).exists():
        existing_df = pd.read_excel(file_path, dtype=str)
        if not existing_df.empty and "期号" in existing_df.columns:
            existing_df["期号"] = existing_df["期号"].astype(str).str.strip()
            latest_code = existing_df["期号"].max()

    new_records = []
    source_used = ""
    errors = []

    # 优先使用 500 彩票网（海外云端服务器不易被 403 拦截，且单次请求即可拉取全部历史）
    try:
        new_records = fetch_from_500(latest_code)
        source_used = "500彩票网"
    except Exception as e1:
        errors.append(f"500彩票网失败: {e1}")
        try:
            new_records = fetch_from_cwl(latest_code, cookie_str)
            source_used = "福彩官网"
        except Exception as e2:
            errors.append(f"福彩官网失败: {e2}")
            return 0, latest_code, "", "；".join(errors)

    if not new_records:
        return 0, latest_code, source_used, None

    new_df = pd.DataFrame(new_records)
    if existing_df is not None and not existing_df.empty:
        merged_df = pd.concat([existing_df, new_df], ignore_index=True)
    else:
        merged_df = new_df

    merged_df = (
        merged_df.drop_duplicates(subset=["期号"], keep="last")
        .sort_values(by="期号", ascending=True)
        .reset_index(drop=True)
    )
    merged_df.to_excel(file_path, index=False, engine="openpyxl")
    return len(new_records), merged_df["期号"].iloc[-1], source_used, None


@st.cache_data
def load_data(file_source):
    df = pd.read_excel(file_source, dtype=str)
    df = df.sort_values(by="期号", ascending=True).reset_index(drop=True)
    for col in RED_COLS + ["蓝球"]:
        df[col] = df[col].str.strip().str.zfill(2)
    df["年份"] = pd.to_datetime(df["开奖日期"], errors="coerce").dt.year
    df["年份"] = df["年份"].fillna(df["期号"].str[:4].astype(int)).astype(int)
    return df


def calc_ball_stats(df, cols, all_nums, label_col):
    total_draws = len(df)
    counts = Counter(df[cols].values.ravel()) if isinstance(cols, list) else Counter(df[cols])

    rows = []
    for num in all_nums:
        hit_mask = df[cols].eq(num).any(axis=1) if isinstance(cols, list) else (df[cols] == num)
        hit_idx = df.index[hit_mask].tolist()
        if hit_idx:
            current_omission = (total_draws - 1) - hit_idx[-1]
            gaps = [hit_idx[0]] + [hit_idx[i] - hit_idx[i - 1] - 1 for i in range(1, len(hit_idx))] + [current_omission]
            max_omission = max(gaps)
        else:
            current_omission = total_draws
            max_omission = total_draws

        cnt = counts[num]
        rows.append(
            {
                label_col: num,
                "出现次数": cnt,
                "出现概率(%)": round(cnt / total_draws * 100, 2) if total_draws else 0,
                "当前遗漏": current_omission,
                "最大遗漏": max_omission,
            }
        )
    return pd.DataFrame(rows)


def calc_consecutive_stats(df):
    total_draws = len(df)
    max_consec_counter = Counter()
    pair_counter = Counter()
    has_consec = 0

    for _, row in df[RED_COLS].iterrows():
        nums = sorted(int(x) for x in row.values)
        max_run, cur_run = 1, 1
        for i in range(1, len(nums)):
            if nums[i] == nums[i - 1] + 1:
                cur_run += 1
                pair_counter[f"{nums[i - 1]:02d}-{nums[i]:02d}"] += 1
            else:
                max_run = max(max_run, cur_run)
                cur_run = 1
        max_run = max(max_run, cur_run)
        if max_run >= 2:
            has_consec += 1
        label = "无连号" if max_run == 1 else (f"{max_run}连号" if max_run <= 3 else "4连号及以上")
        max_consec_counter[label] += 1

    order = ["无连号", "2连号", "3连号", "4连号及以上"]
    summary_df = pd.DataFrame(
        [
            {
                "最大连号类型": k,
                "出现期数": max_consec_counter[k],
                "占比(%)": round(max_consec_counter[k] / total_draws * 100, 2) if total_draws else 0,
            }
            for k in order
        ]
    )
    pairs_df = pd.DataFrame(
        [(p, c, round(c / total_draws * 100, 2)) for p, c in pair_counter.most_common()],
        columns=["连号组合", "出现次数", "出现概率(%)"],
    )
    consec_ratio = round(has_consec / total_draws * 100, 2) if total_draws else 0
    return summary_df, pairs_df, consec_ratio


def weighted_sample_without_replacement(population, weights, k):
    """不放回加权随机抽样"""
    pool = list(population)
    w = [max(float(x), 1e-6) for x in weights]
    chosen = []
    for _ in range(k):
        pick = random.choices(pool, weights=w, k=1)[0]
        idx = pool.index(pick)
        chosen.append(pick)
        pool.pop(idx)
        w.pop(idx)
    return sorted(chosen)


@st.cache_data
def build_history_index(df):
    """为全历史数据建立撞号检测索引"""
    exact_map = {}
    history_records = []
    for _, row in df.iterrows():
        reds = tuple(sorted(row[RED_COLS].tolist()))
        blue = row["蓝球"]
        info = f"第 {row['期号']} 期 ({row['开奖日期']})"
        exact_map.setdefault((reds, blue), []).append(info)
        history_records.append((set(reds), blue, info))
    return exact_map, history_records


def check_collision(reds_tuple, blue_num, exact_map, history_records):
    """检测是否开出过一等奖，并返回历史最高命中情况"""
    first_prize_hits = exact_map.get((reds_tuple, blue_num), [])
    target_reds = set(reds_tuple)
    best_score = (-1, -1)
    best_info = ""

    for hist_reds, hist_blue, info in history_records:
        red_hit = len(target_reds & hist_reds)
        blue_hit = 1 if blue_num == hist_blue else 0
        if (red_hit, blue_hit) > best_score:
            best_score = (red_hit, blue_hit)
            best_info = info

    return first_prize_hits, best_score, best_info


# --- 侧边栏：数据更新与筛选控制 ---
st.sidebar.title("⚙️ 数据与筛选设置")

if "update_msg" in st.session_state:
    msg_type, msg_text = st.session_state.pop("update_msg")
    getattr(st.sidebar, msg_type)(msg_text)

with st.sidebar.expander("高级设置（备用 Cookie）"):
    custom_cookie = st.text_input("福彩官网 Cookie（可选）", type="password")

if st.sidebar.button("🔄 一键更新最新开奖数据", use_container_width=True, type="primary"):
    with st.spinner("正在拉取最新双色球历史开奖数据..."):
        added, newest_code, source_used, err = fetch_incremental_ssq(DEFAULT_FILE, custom_cookie)
    if err:
        st.sidebar.error(err)
    elif added > 0:
        load_data.clear()
        st.session_state["update_msg"] = (
            "success",
            f"更新成功（数据源：{source_used}）！新增 {added} 期，当前最新期号：{newest_code}",
        )
        st.rerun()
    else:
        st.sidebar.info(f"当前已是最新数据（最新期号：{newest_code}），无需更新。")

uploaded = st.sidebar.file_uploader("或手动上传双色球 Excel（可选）", type=["xlsx"])

if uploaded is not None:
    raw_df = load_data(uploaded)
elif Path(DEFAULT_FILE).exists():
    raw_df = load_data(DEFAULT_FILE)
else:
    st.info(f"本地尚未找到 `{DEFAULT_FILE}`。请直接点击左侧 **「🔄 一键更新最新开奖数据」** 自动拉取历史数据，或上传已有 Excel。")
    st.stop()

st.sidebar.divider()
filter_mode = st.sidebar.radio("筛选方式", ["按年份区间", "按最近 N 期", "按自定义期号区间"])

if filter_mode == "按年份区间":
    min_year, max_year = int(raw_df["年份"].min()), int(raw_df["年份"].max())
    year_range = st.sidebar.slider("选择年份范围", min_year, max_year, (min_year, max_year))
    filtered_df = raw_df[(raw_df["年份"] >= year_range[0]) & (raw_df["年份"] <= year_range[1])].reset_index(drop=True)
elif filter_mode == "按最近 N 期":
    n_draws = st.sidebar.slider("选择最近期数", min_value=10, max_value=len(raw_df), value=min(100, len(raw_df)), step=10)
    filtered_df = raw_df.tail(n_draws).reset_index(drop=True)
else:
    issues = raw_df["期号"].tolist()
    start_issue, end_issue = st.sidebar.select_slider("选择期号区间", options=issues, value=(issues[0], issues[-1]))
    filtered_df = raw_df[(raw_df["期号"] >= start_issue) & (raw_df["期号"] <= end_issue)].reset_index(drop=True)

if filtered_df.empty:
    st.warning("当前筛选区间无数据，请调整筛选条件。")
    st.stop()

# --- 核心计算 ---
red_df = calc_ball_stats(filtered_df, RED_COLS, [f"{i:02d}" for i in range(1, 34)], "红球号码")
blue_df = calc_ball_stats(filtered_df, "蓝球", [f"{i:02d}" for i in range(1, 17)], "蓝球号码")
consec_summary_df, consec_pairs_df, consec_ratio = calc_consecutive_stats(filtered_df)

# --- 顶部 KPI 概览 ---
st.title("🎱 双色球历史数据交互分析看板")
latest = filtered_df.iloc[-1]
latest_reds = " ".join(latest[RED_COLS].tolist())

k1, k2, k3, k4 = st.columns(4)
k1.metric("当前区间总期数", f"{len(filtered_df)} 期")
k2.metric("期号范围", f"{filtered_df['期号'].iloc[0]} ~ {latest['期号']}")
k3.metric("含连号期数占比", f"{consec_ratio}%")
k4.metric(f"区间最新期 ({latest['期号']})", f"{latest_reds} + {latest['蓝球']}")

st.divider()

# --- 主体多标签页 ---
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    ["🔥 红蓝球冷热频率", "⏳ 遗漏值分析", "🔗 连号规律", "📋 原始数据明细", "🎲 随机选号与撞号检测"]
)

with tab1:
    hot_reds = set(red_df.nlargest(5, "出现次数")["红球号码"])
    cold_reds = set(red_df.nsmallest(5, "出现次数")["红球号码"])
    red_df["冷热标记"] = red_df["红球号码"].apply(
        lambda x: "热号 (Top 5)" if x in hot_reds else ("冷号 (Bottom 5)" if x in cold_reds else "常规")
    )
    fig_red = px.bar(
        red_df,
        x="红球号码",
        y="出现次数",
        color="冷热标记",
        color_discrete_map={"热号 (Top 5)": "#C0392B", "常规": "#E74C3C", "冷号 (Bottom 5)": "#95A5A6"},
        hover_data=["出现概率(%)", "当前遗漏", "最大遗漏"],
        title="红球出现频率分布（悬停查看概率与遗漏）",
    )
    red_avg = red_df["出现次数"].mean()
    fig_red.add_hline(y=red_avg, line_dash="dash", line_color="#2C3E50", annotation_text=f"均值: {red_avg:.1f}")
    fig_red.update_layout(xaxis_type="category", height=420)
    st.plotly_chart(fig_red, use_container_width=True)

    hot_blues = set(blue_df.nlargest(3, "出现次数")["蓝球号码"])
    cold_blues = set(blue_df.nsmallest(3, "出现次数")["蓝球号码"])
    blue_df["冷热标记"] = blue_df["蓝球号码"].apply(
        lambda x: "热号 (Top 3)" if x in hot_blues else ("冷号 (Bottom 3)" if x in cold_blues else "常规")
    )
    fig_blue = px.bar(
        blue_df,
        x="蓝球号码",
        y="出现次数",
        color="冷热标记",
        color_discrete_map={"热号 (Top 3)": "#1F618D", "常规": "#3498DB", "冷号 (Bottom 3)": "#95A5A6"},
        hover_data=["出现概率(%)", "当前遗漏", "最大遗漏"],
        title="蓝球出现频率分布",
    )
    blue_avg = blue_df["出现次数"].mean()
    fig_blue.add_hline(y=blue_avg, line_dash="dash", line_color="#2C3E50", annotation_text=f"均值: {blue_avg:.1f}")
    fig_blue.update_layout(xaxis_type="category", height=380)
    st.plotly_chart(fig_blue, use_container_width=True)

with tab2:
    c1, c2 = st.columns(2)
    with c1:
        fig_red_om = go.Figure()
        fig_red_om.add_trace(go.Bar(x=red_df["红球号码"], y=red_df["当前遗漏"], name="当前遗漏", marker_color="#E67E22"))
        fig_red_om.add_trace(go.Scatter(x=red_df["红球号码"], y=red_df["最大遗漏"], name="区间最大遗漏", mode="lines+markers", line=dict(color="#2C3E50")))
        fig_red_om.update_layout(title="红球当前遗漏 vs 区间最大遗漏", xaxis_type="category", yaxis_title="期数", height=420)
        st.plotly_chart(fig_red_om, use_container_width=True)

    with c2:
        fig_blue_om = go.Figure()
        fig_blue_om.add_trace(go.Bar(x=blue_df["蓝球号码"], y=blue_df["当前遗漏"], name="当前遗漏", marker_color="#2980B9"))
        fig_blue_om.add_trace(go.Scatter(x=blue_df["蓝球号码"], y=blue_df["最大遗漏"], name="区间最大遗漏", mode="lines+markers", line=dict(color="#2C3E50")))
        fig_blue_om.update_layout(title="蓝球当前遗漏 vs 区间最大遗漏", xaxis_type="category", yaxis_title="期数", height=420)
        st.plotly_chart(fig_blue_om, use_container_width=True)

    st.subheader("红球 / 蓝球遗漏与频率明细表")
    t1, t2 = st.columns(2)
    t1.dataframe(red_df.sort_values("当前遗漏", ascending=False), use_container_width=True, hide_index=True)
    t2.dataframe(blue_df.sort_values("当前遗漏", ascending=False), use_container_width=True, hide_index=True)

with tab3:
    col_l, col_r = st.columns(2)
    with col_l:
        fig_consec = px.bar(
            consec_summary_df,
            x="最大连号类型",
            y="出现期数",
            text="占比(%)",
            color="最大连号类型",
            color_discrete_sequence=["#7F8C8D", "#F39C12", "#E67E22", "#D35400"],
            title="每期最大连号类型分布",
        )
        fig_consec.update_traces(texttemplate="%{y}期 (%{text}%)", textposition="outside")
        fig_consec.update_layout(showlegend=False, height=420)
        st.plotly_chart(fig_consec, use_container_width=True)

    with col_r:
        top15 = consec_pairs_df.head(15).iloc[::-1]
        fig_pairs = px.bar(
            top15,
            x="出现次数",
            y="连号组合",
            orientation="h",
            text="出现概率(%)",
            color="出现次数",
            color_continuous_scale="Teal",
            title="高频两连号组合 Top 15",
        )
        fig_pairs.update_traces(texttemplate="%{x}次 (%{text}%)", textposition="outside")
        fig_pairs.update_layout(coloraxis_showscale=False, height=420)
        st.plotly_chart(fig_pairs, use_container_width=True)

with tab4:
    st.dataframe(filtered_df.iloc[::-1], use_container_width=True, hide_index=True)
    csv_bytes = filtered_df.to_csv(index=False).encode("utf-8-sig")
    st.download_button("⬇️ 导出当前筛选区间为 CSV", data=csv_bytes, file_name="双色球筛选数据.csv", mime="text/csv")

with tab5:
    st.subheader("🎲 加权随机选号器 & 全历史撞号检测")
    st.caption("权重基于左侧当前筛选区间的冷热统计计算；撞号检测始终覆盖 2003 年至今的全部历史开奖记录。")

    col_m1, col_m2, col_m3 = st.columns([2, 2, 1])
    with col_m1:
        strategy = st.radio(
            "选号权重策略",
            ["完全随机（等概率）", "偏向热号（高频加权）", "偏向冷号（低频加权）"],
            horizontal=True,
        )
    with col_m2:
        strength = st.slider(
            "冷热倾向强度（仅加权模式生效）",
            min_value=1.0,
            max_value=5.0,
            value=2.0,
            step=0.5,
            disabled=(strategy == "完全随机（等概率）"),
        )
    with col_m3:
        num_bets = st.number_input("生成注数", min_value=1, max_value=10, value=5, step=1)

    if st.button("🎰 生成号码并检测历史撞号", type="primary"):
        red_nums = red_df["红球号码"].tolist()
        blue_nums = blue_df["蓝球号码"].tolist()

        if strategy == "完全随机（等概率）":
            red_weights = [1.0] * len(red_nums)
            blue_weights = [1.0] * len(blue_nums)
        elif strategy == "偏向热号（高频加权）":
            red_weights = [(c + 1) ** strength for c in red_df["出现次数"]]
            blue_weights = [(c + 1) ** strength for c in blue_df["出现次数"]]
        else:
            max_r = red_df["出现次数"].max() + 1
            max_b = blue_df["出现次数"].max() + 1
            red_weights = [(max_r - c) ** strength for c in red_df["出现次数"]]
            blue_weights = [(max_b - c) ** strength for c in blue_df["出现次数"]]

        exact_map, history_records = build_history_index(raw_df)
        results = []

        for i in range(1, int(num_bets) + 1):
            picked_reds = weighted_sample_without_replacement(red_nums, red_weights, 6)
            picked_blue = random.choices(blue_nums, weights=blue_weights, k=1)[0]

            hits, best_score, best_info = check_collision(
                tuple(picked_reds), picked_blue, exact_map, history_records
            )

            status = f"⚠️ 曾中一等奖：{', '.join(hits)}" if hits else "✅ 历史未开出过一等奖"
            results.append(
                {
                    "序号": f"第 {i} 注",
                    "红球号码": "  ".join(picked_reds),
                    "蓝球": picked_blue,
                    "一等奖撞号检测": status,
                    "历史最高命中": f"{best_score[0]} 红 + {best_score[1]} 蓝（{best_info}）",
                }
            )

        st.dataframe(pd.DataFrame(results), use_container_width=True, hide_index=True)
        st.info("提示：彩票每次开奖均为独立随机事件，历史冷热权重与撞号检测仅用于数据趣味分析，不具备预测中奖概率的作用。")
