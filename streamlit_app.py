"""
YouTube トレンドトラッカー - Streamlit版
YouTube Data API v3で急上昇動画を自動取得
"""

import streamlit as st
import pandas as pd
from datetime import datetime
from io import BytesIO
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ページ設定
st.set_page_config(
    page_title="YouTube トレンドトラッカー",
    page_icon="🎬",
    layout="wide",
    initial_sidebar_state="expanded"
)

# カスタムCSS
st.markdown("""
<style>
    .main { background: linear-gradient(135deg, #0f0f1e 0%, #1a1a2e 100%); }
    h1 { color: #FF0000; font-weight: 800; }
    .stButton>button {
        background: linear-gradient(135deg, #FF0000, #CC0000);
        color: white; font-weight: 700; border-radius: 10px;
        padding: 0.5rem 2rem; border: none;
    }
</style>
""", unsafe_allow_html=True)

# セッション状態
if 'data' not in st.session_state:
    st.session_state.data = []
if 'api_key' not in st.session_state:
    st.session_state.api_key = ""

def fetch_trending_videos(api_key, region_code="JP", max_results=50, category_id=None):
    """YouTube Data API v3で急上昇動画を取得"""
    try:
        url = "https://www.googleapis.com/youtube/v3/videos"
        params = {
            "part": "snippet,statistics",
            "chart": "mostPopular",
            "regionCode": region_code,
            "maxResults": max_results,
            "key": api_key
        }
        
        if category_id:
            params["videoCategoryId"] = category_id
        
        response = requests.get(url, params=params, timeout=10)
        response.raise_for_status()
        data = response.json()
        
        videos = []
        for item in data.get("items", []):
            snippet = item.get("snippet", {})
            stats = item.get("statistics", {})
            
            video = {
                "title": snippet.get("title", ""),
                "channel_title": snippet.get("channelTitle", ""),
                "url": f"https://www.youtube.com/watch?v={item.get('id', '')}",
                "views": int(stats.get("viewCount", 0)),
                "likes": int(stats.get("likeCount", 0)),
                "comments": int(stats.get("commentCount", 0)),
                "published_at": snippet.get("publishedAt", "")[:10],
                "tags": ", ".join(snippet.get("tags", [])[:5]),
                "collected_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            }
            videos.append(video)
        
        return videos, None
    except Exception as e:
        return [], f"エラー: {str(e)}"

def create_excel(data):
    """Excelファイルを生成"""
    wb = Workbook()
    ws = wb.active
    ws.title = "YouTube急上昇"
    
    headers = ["No.", "動画タイトル", "チャンネル名", "再生数", "いいね数", "コメント数", 
               "投稿日", "タグ", "URL", "取得日時"]
    
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="FF0000")
        cell.alignment = Alignment(horizontal="center")
    
    for row_idx, item in enumerate(data, 2):
        ws.cell(row=row_idx, column=1, value=row_idx-1)
        ws.cell(row=row_idx, column=2, value=item.get("title", ""))
        ws.cell(row=row_idx, column=3, value=item.get("channel_title", ""))
        ws.cell(row=row_idx, column=4, value=item.get("views", 0))
        ws.cell(row=row_idx, column=5, value=item.get("likes", 0))
        ws.cell(row=row_idx, column=6, value=item.get("comments", 0))
        ws.cell(row=row_idx, column=7, value=item.get("published_at", ""))
        ws.cell(row=row_idx, column=8, value=item.get("tags", ""))
        ws.cell(row=row_idx, column=9, value=item.get("url", ""))
        ws.cell(row=row_idx, column=10, value=item.get("collected_at", ""))
    
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 25
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 12
    ws.column_dimensions["G"].width = 12
    ws.column_dimensions["H"].width = 30
    ws.column_dimensions["I"].width = 45
    ws.column_dimensions["J"].width = 18
    
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

# ヘッダー
st.title("🎬 YouTube トレンドトラッカー")
st.markdown("**YouTube Data API v3** で急上昇動画を自動取得")

# サイドバー
with st.sidebar:
    st.header("⚙️ 設定")
    
    api_key = st.text_input(
        "YouTube Data API Key",
        type="password",
        value=st.session_state.api_key,
        help="Google Cloud ConsoleでAPI Keyを取得"
    )
    
    if api_key:
        st.session_state.api_key = api_key
    
    st.markdown("---")
    st.subheader("📊 取得設定")
    
    region = st.selectbox(
        "国・地域",
        ["JP", "US", "KR", "GB", "IN"],
        index=0
    )
    
    max_results = st.slider("取得件数", 10, 50, 50, 5)
    
    category = st.selectbox(
        "カテゴリ",
        [("すべて", None), ("音楽", "10"), ("ゲーム", "20"), ("エンタメ", "24")],
        format_func=lambda x: x[0]
    )
    
    st.markdown("---")
    
    if st.button("🔄 急上昇動画を取得", use_container_width=True):
        if not api_key:
            st.error("⚠️ API Keyを入力してください")
        else:
            with st.spinner("取得中..."):
                videos, error = fetch_trending_videos(
                    api_key, region, max_results, category[1]
                )
                
                if error:
                    st.error(f"❌ {error}")
                elif videos:
                    st.session_state.data = videos
                    st.success(f"✅ {len(videos)} 件取得！")
                    st.rerun()
    
    if st.button("🗑️ クリア", use_container_width=True):
        st.session_state.data = []
        st.rerun()

# メインエリア
if not st.session_state.data:
    st.info("👈 API Keyを入力して「急上昇動画を取得」をクリック")
    st.markdown("### 📖 API Key取得方法")
    st.markdown("""
    1. [Google Cloud Console](https://console.cloud.google.com/) にアクセス
    2. プロジェクト作成
    3. YouTube Data API v3 を有効化
    4. 認証情報作成 → APIキー
    5. キーをコピーして左に貼り付け
    
    **無料枠**: 1日10,000クォータ
    """)
else:
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric("動画数", f"{len(st.session_state.data)} 件")
    with col2:
        st.metric("総再生数", f"{sum(d.get('views', 0) for d in st.session_state.data):,}")
    with col3:
        st.metric("総いいね", f"{sum(d.get('likes', 0) for d in st.session_state.data):,}")
    with col4:
        st.metric("チャンネル数", f"{len(set(d.get('channel_title', '') for d in st.session_state.data))}")
    
    st.divider()
    
    df = pd.DataFrame(st.session_state.data)
    
    sort_by = st.selectbox("並び替え", ["再生数", "いいね数", "コメント数"])
    col_map = {"再生数": "views", "いいね数": "likes", "コメント数": "comments"}
    df = df.sort_values(col_map[sort_by], ascending=False)
    
    st.dataframe(
        df[["title", "channel_title", "views", "likes", "comments", "url"]],
        column_config={
            "url": st.column_config.LinkColumn("URL", display_text="🔗"),
            "title": "タイトル",
            "channel_title": "チャンネル",
            "views": st.column_config.NumberColumn("再生数", format="%d"),
            "likes": st.column_config.NumberColumn("いいね", format="%d"),
            "comments": st.column_config.NumberColumn("コメント", format="%d"),
        },
        hide_index=True,
        use_container_width=True,
        height=500
    )
    
    st.divider()
    st.subheader("📊 Excel")
    
    excel_buffer = create_excel(st.session_state.data)
    st.download_button(
        label="📥 ダウンロード",
        data=excel_buffer,
        file_name=f"YouTube_{datetime.now():%Y%m%d_%H%M}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
