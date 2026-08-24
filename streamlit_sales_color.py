# 匯入所需套件
import streamlit as st          # 用於建立網頁互動介面
import pandas as pd             # 用於資料清理、篩選與運算
import plotly.express as px     # 用於繪製互動式圖表
import io                       # 用於記憶體內的二進位檔案流處理 (Excel 下載)

# -----------------------------------------------------------
# 1. 頁面基本設定與標題
# -----------------------------------------------------------
# st.set_page_config 必須是 Streamlit 腳本的第一個指令
# page_title: 瀏覽器分頁標題 / page_icon: 分頁圖示 / layout="wide": 讓網頁內容填滿整個螢幕寬度
st.set_page_config(page_title="銷售儀表板", page_icon="📊", layout="wide")

# 設定網頁主標題與副標題
st.title("📊 銷售數據儀表板")
st.caption("AI 商業數據分析｜阿亮老師")

# -----------------------------------------------------------
# 2. 側邊欄：檔案上傳區塊
# -----------------------------------------------------------
# 在側邊欄建立一個檔案上傳元件，限制只能上傳 Excel 檔 (.xlsx)
uploaded = st.sidebar.file_uploader("📁 上傳 sales_data.xlsx", type=["xlsx"])

# 若使用者尚未上傳檔案，顯示提示訊息並停止執行後續的程式碼
if uploaded is None:
    st.info("👈 請從左側上傳 Excel 銷售資料檔")
    st.stop()  # 終止程式往下跑，避免因沒有資料而報錯

# -----------------------------------------------------------
# 3. 資料讀取與快取 (Cache)
# -----------------------------------------------------------
# @st.cache_data 是一個裝飾器，可以把讀取過的資料暫存在記憶體中
# 這樣使用者在調整篩選條件時，就不需要每次都重新讀取 Excel，大幅提升效能
@st.cache_data
def load_data(file):
    # 讀取 Excel 中的 '銷售資料' 工作表
    df = pd.read_excel(file, sheet_name='銷售資料')
    
    # 資料清理：將 '業務' 與 '區域' 欄位中的空值 (NaN) 填補為 '未指定'
    df['業務'] = df['業務'].fillna('未指定')
    df['區域'] = df['區域'].fillna('未指定')
    
    # 型態轉換：確保 '日期' 欄位是 datetime 時間格式，方便後續篩選
    df['日期'] = pd.to_datetime(df['日期'])
    
    # 新增欄位：萃取出 '年月' (例如 2026-06)，並轉成字串，用於後續的每月趨勢圖
    df['年月'] = df['日期'].dt.to_period('M').astype(str)
    
    return df

# 呼叫自訂函數載入資料
df = load_data(uploaded)
# 在畫面上顯示成功讀取了幾筆資料
st.success(f"✅ 讀入 {len(df)} 筆")

# -----------------------------------------------------------
# 4. 側邊欄：互動式篩選條件
# -----------------------------------------------------------
st.sidebar.subheader("🔍 篩選")

# 【日期篩選】
# 取得原始資料中，日期的最小值 (最早) 與最大值 (最晚)
min_d, max_d = df['日期'].min(), df['日期'].max()

# 建立日期選擇器，預設選取範圍為全部資料 (min_d 到 max_d)
d_range = st.sidebar.date_input("📅 日期", value=(min_d, max_d),
                                 min_value=min_d, max_value=max_d)

# 【防呆機制】：處理使用者在日曆上只點擊「開始日」，還沒點擊「結束日」的瞬間狀態
if isinstance(d_range, (tuple, list)) and len(d_range) == 2:
    start_date, end_date = d_range
else:
    # 若只點了一個日期，預設先抓全部範圍，防止程式報 IndexError
    start_date, end_date = min_d, max_d

# 【自動調整邊界】：防止手動輸入或異常狀態導致日期超出資料庫極限
start_dt = max(pd.to_datetime(start_date), pd.to_datetime(min_d))
end_dt = min(pd.to_datetime(end_date), pd.to_datetime(max_d))

# 【區域篩選】
regions = df['區域'].unique().tolist()
sel_r = st.sidebar.multiselect("🗺️ 區域", regions, default=regions)

# 【類別篩選】
cats = df['類別'].unique().tolist()
sel_c = st.sidebar.multiselect("📦 類別", cats, default=cats)

# -----------------------------------------------------------
# 5. 側邊欄：圖表配色選項 (新增 4 種配色對應選單)
# -----------------------------------------------------------
st.sidebar.markdown("---")
st.sidebar.subheader("🎨 圖表配色選項")

# 長條圖配色字典 (包含 4 種獨立主題色)
BAR_COLOR_OPTIONS = {
    "🟠 活力暖橘": ["#D35400"],
    "🔵 湛藍海洋": ["#2980B9"],
    "🟢 翡翠森林": ["#27AE60"],
    "🟣 高雅紫羅蘭": ["#8E44AD"]
}

# 圓餅圖配色字典 (包含 4 種專屬漸層色彩)
PIE_COLOR_OPTIONS = {
    "🍊 暖橘漸層": px.colors.sequential.Oranges_r,
    "🌊 湛藍漸層": px.colors.sequential.Blues_r,
    "🌲 翡翠漸層": px.colors.sequential.Greens_r,
    "🍇 紫羅蘭漸層": px.colors.sequential.Purples_r
}

# 讓使用者在側邊欄選擇長條圖配色
selected_bar_theme = st.sidebar.selectbox(
    "📊 長條圖配色",
    options=list(BAR_COLOR_OPTIONS.keys()),
    index=0
)
selected_bar_color = BAR_COLOR_OPTIONS[selected_bar_theme]

# 讓使用者在側邊欄選擇圓餅圖配色
selected_pie_theme = st.sidebar.selectbox(
    "🥧 圓餅圖配色",
    options=list(PIE_COLOR_OPTIONS.keys()),
    index=0
)
selected_pie_color = PIE_COLOR_OPTIONS[selected_pie_theme]

# -----------------------------------------------------------
# 6. 套用篩選條件產生新資料表 (df_f)
# -----------------------------------------------------------
df_f = df[
    (df['日期'] >= start_dt) &     # 條件1: 大於等於開始日
    (df['日期'] <= end_dt) &       # 條件2: 小於等於結束日
    (df['區域'].isin(sel_r)) &     # 條件3: 區域必須在使用者勾選的清單中
    (df['類別'].isin(sel_c))       # 條件4: 類別必須在使用者勾選的清單中
]

st.sidebar.caption(f"已篩選：{len(df_f)} 筆")

# -----------------------------------------------------------
# 7. 儀表板頂端：四大關鍵指標 (Metrics)
# -----------------------------------------------------------
col1, col2, col3, col4 = st.columns(4)

with col1:
    st.metric("💰 總銷售額", f"${df_f['銷售額'].sum():,.0f}")
with col2:
    st.metric("🧾 平均客單", f"${df_f['銷售額'].mean():,.0f}")
with col3:
    st.metric("📦 商品數", df_f['商品'].nunique())
with col4:
    abn = ((df_f['銷售數量'] - df_f['銷售數量'].mean()).abs()
           > 2 * df_f['銷售數量'].std()).sum()
    st.metric("🚨 異常筆數", abn)

# -----------------------------------------------------------
# 8. 圖表區 1：每月銷售趨勢圖 (折線圖)
# -----------------------------------------------------------
monthly = df_f.groupby('年月')['銷售額'].sum().reset_index()

fig = px.line(monthly, x='年月', y='銷售額',
              markers=True,
              title='每月銷售趨勢',
              color_discrete_sequence=['#D35400'])

fig.update_traces(line=dict(width=3), marker=dict(size=10),
                  hovertemplate='%{x}<br>銷售額：$%{y:,.0f}<extra></extra>')

fig.update_layout(height=400, yaxis_tickformat='$,.0f',
                  hovermode='x unified')

st.plotly_chart(fig, width='stretch')

# -----------------------------------------------------------
# 9. 圖表區 2：左右並排的橫條圖與圓餅圖 (套用所選配色)
# -----------------------------------------------------------
left, right = st.columns(2)

with left:
    # 【商品 Top 10 橫條圖】
    top10 = df_f.groupby('商品')['銷售額'].sum()\
                .sort_values(ascending=True).tail(10).reset_index()
    
    # 套用使用者選擇的長條圖配色 (selected_bar_color)
    fig1 = px.bar(top10, x='銷售額', y='商品', orientation='h',
                  title='🏆 商品 Top 10',
                  color_discrete_sequence=selected_bar_color, 
                  text_auto=',.0f')
    
    fig1.update_layout(height=450)
    st.plotly_chart(fig1, width='stretch')

with right:
    # 【區域銷售占比圓餅圖】
    region = df_f.groupby('區域')['銷售額'].sum().reset_index()
    
    # 套用使用者選擇的圓餅圖漸層配色 (selected_pie_color)
    fig2 = px.pie(region, values='銷售額', names='區域',
                  title='🗺️ 區域銷售占比',
                  color_discrete_sequence=selected_pie_color)
    
    fig2.update_traces(textposition='inside', textinfo='percent+label')
    fig2.update_layout(height=450)
    
    st.plotly_chart(fig2, width='stretch')

# -----------------------------------------------------------
# 10. 資料表與下載區塊
# -----------------------------------------------------------
st.subheader("📋 篩選後資料表")
st.dataframe(df_f, width='stretch', height=320)

csv = df_f.to_csv(index=False, encoding='utf-8-sig').encode('utf-8-sig')

col_csv, col_excel = st.columns(2)

with col_csv:
    st.download_button(
        label="⬇️ 下載 CSV", 
        data=csv,
        file_name=f"sales_{pd.Timestamp.now():%Y%m%d_%H%M%S}.csv",
        mime="text/csv",
        width='stretch'
    )

with col_excel:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as w:
        df_f.to_excel(w, sheet_name='原始資料', index=False)
        
    st.download_button(
        label="⬇️ 下載 Excel", 
        data=buf.getvalue(),
        file_name="sales_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width='stretch'
    )