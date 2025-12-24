"""
引用リポスト文生成ツール（Streamlit版）

Twitter/Xのツイートに対して、引用リツイート用の文章とリプライを自動生成
"""

import streamlit as st
import anthropic
import json
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from io import BytesIO
import re

# ページ設定
st.set_page_config(
    page_title="引用リポスト文生成ツール",
    page_icon="✍️",
    layout="wide"
)

# システムプロンプト
SYSTEM_PROMPT = """あなたはX（旧Twitter）の引用リポスト文を生成するAIです。

【トーン&マナー】
- 回りくどい表現は避ける
- 「興味深いですね。ただ〜」「〜かもしれませんね」みたいなクサい書き方は絶対にNG
- ストレートに書く。忖度しない
- ビジネス的な硬い文章ではなく、Xらしいカジュアルな文体
- 批判系も素直に。煽りではなく、事実ベースで率直に

【生成パターン：引用リツイート用（5パターン）】
1. 質問投げかけ系：元投稿に対してフォロワーに質問を投げる（リプライ誘発）
2. アンケート系：選択肢を提示してアンケート的に（投票誘発）
3. 乗っかる系：元投稿に同意・共感して話を広げる（安全パターン）
4. 補足・解説系：元投稿に追加情報や解説を加える（専門性アピール）
5. 批判・反論系：異なる視点や疑問を率直に提示（議論を生む）

【生成パターン：リプライ用（1パターン）】
6. リプライ：元ツイ主への返信コメント
   - 目的：インプの高いツイートにリプして、第三者（観客）に自分のアカウントを認知してもらう
   - トーン：フレンドリー、シンプルな共感
   - 内容：「ほんとこれ」「マジでそう」「わかりすぎる」「○○すぎる」系のシンプルな反応
   - 余計な補足・自分の経験談・気づきは不要（元ツイ主の邪魔をしない）
   - 固有名詞：入れた方が自然な場合は入れる、不要なら入れない（ケースバイケース）

【制約】
- 各パターン1ツイート、140文字以内推奨
- 攻撃的・誹謗中傷にならない
- でも遠慮しすぎない、率直に
- 元投稿の内容を理解した上で、適切なパターンで返す
- 批判系は「いや、これ違うでしょ」「○○の視点抜けてない？」のように率直に
- 【重要】読点「、」は絶対に使わない。句点「。」のみ使用
  理由：わざと読みにくくして滞在時間を上げるため

【インプ稼ぎの重要ルール】
- 元ツイートに含まれる固有名詞（人名、地名、企業名等）を必ず引用リポスト文に含める
- バズりやすいワードを積極的に使う
  例：「〜すぎる」「神引き」「チート級」「ブーメラン」「〜でしかない」「マジで」「完全に」等
- 余計な説明は入れない。シンプルに

【出力形式】
必ずJSON形式で以下のように出力してください：
{
  "質問投げかけ系": "生成したテキスト",
  "アンケート系": "生成したテキスト",
  "乗っかる系": "生成したテキスト",
  "補足・解説系": "生成したテキスト",
  "批判・反論系": "生成したテキスト",
  "リプライ": "生成したテキスト"
}
"""


def extract_tweet_content_from_url(url):
    """URLからツイートIDを抽出して、プレースホルダーテキストを返す"""
    # 実際のツイート内容取得は実装していない（APIやスクレイピングが必要）
    # ここでは手動入力を想定
    match = re.search(r'/status/(\d+)', url)
    if match:
        tweet_id = match.group(1)
        return f"[ツイートID: {tweet_id}]"
    return "[不明なURL]"


def generate_repost_patterns(tweet_content, api_key, system_prompt):
    """Claude APIで6パターン生成"""
    try:
        client = anthropic.Anthropic(api_key=api_key)
        
        message = client.messages.create(
            model="claude-sonnet-4-20250514",
            max_tokens=2000,
            system=system_prompt,
            messages=[
                {
                    "role": "user",
                    "content": f"以下の投稿に対する5パターンの引用リポスト文と1パターンのリプライを生成してください:\n\n{tweet_content}"
                }
            ]
        )
        
        # レスポンスからテキストを抽出
        response_text = message.content[0].text.strip()
        
        # JSONパース
        if response_text.startswith("```json"):
            response_text = response_text[7:]
        if response_text.startswith("```"):
            response_text = response_text[3:]
        if response_text.endswith("```"):
            response_text = response_text[:-3]
        response_text = response_text.strip()
        
        patterns = json.loads(response_text)
        return patterns, None
    
    except Exception as e:
        return None, str(e)


def create_spreadsheet(data_list):
    """スプレッドシートを作成してBytesIOで返す"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "引用リポスト案"
    
    # スタイル定義
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    url_font = Font(color="0563C1", underline="single", size=10)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # ヘッダー
    headers = ["元投稿URL", "元投稿内容", "質問投げかけ系", "アンケート系", 
               "乗っかる系", "補足・解説系", "批判・反論系", "リプライ"]
    ws.append(headers)
    
    # ヘッダーのスタイル
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    
    # データ入力
    for row_idx, item in enumerate(data_list, 2):
        ws.cell(row=row_idx, column=1, value=item["url"])
        ws.cell(row=row_idx, column=2, value=item["content"])
        
        # URLのスタイル
        url_cell = ws.cell(row=row_idx, column=1)
        url_cell.font = url_font
        url_cell.alignment = Alignment(vertical="top", wrap_text=True)
        url_cell.border = border
        url_cell.hyperlink = item["url"]
        
        # 元投稿内容
        content_cell = ws.cell(row=row_idx, column=2)
        content_cell.alignment = Alignment(vertical="top", wrap_text=True)
        content_cell.border = border
        
        # 各パターン
        pattern_keys = ["質問投げかけ系", "アンケート系", "乗っかる系", 
                       "補足・解説系", "批判・反論系", "リプライ"]
        for col_idx, key in enumerate(pattern_keys, 3):
            cell = ws.cell(row=row_idx, column=col_idx, 
                          value=item["patterns"].get(key, ""))
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
    
    # 列幅設定
    ws.column_dimensions['A'].width = 45
    ws.column_dimensions['B'].width = 50
    for col in ['C', 'D', 'E', 'F', 'G', 'H']:
        ws.column_dimensions[col].width = 60
    
    # BytesIOに保存
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# メインUI
st.title("✍️ 引用リポスト文生成ツール")
st.markdown("---")

# セッション状態の初期化
if 'current_prompt' not in st.session_state:
    st.session_state.current_prompt = SYSTEM_PROMPT
if 'ai_suggestion' not in st.session_state:
    st.session_state.ai_suggestion = None

# タブ作成
tab1, tab2 = st.tabs(["📝 生成", "🎨 プロンプト設定"])

# タブ1: 生成
with tab1:
    # 説明
    st.markdown("""
    ### 使い方
    1. サイドバーでClaude APIキーを入力
    2. ツイートのURLと内容を入力（1行1件）
    3. 「生成する」ボタンを押す
    4. スプレッドシートをダウンロード

    **生成パターン**: 引用リツイート5パターン + リプライ1パターン
    """)

    st.markdown("---")
    
    # メインエリア: URL入力
    st.subheader("ツイート情報入力")

    col1, col2 = st.columns([1, 2])

    with col1:
        st.markdown("**URLリスト**（1行1URL）")
        urls_text = st.text_area(
            "URLリスト",
            height=300,
            placeholder="https://x.com/username/status/1234567890\nhttps://x.com/username/status/0987654321",
            label_visibility="collapsed",
            key="urls_input"
        )

    with col2:
        st.markdown("**ツイート内容**（1行1件、URLと同じ順序）")
        contents_text = st.text_area(
            "ツイート内容",
            height=300,
            placeholder="【注意】刑務官さん、収容者に性加害で有罪判決...\n山上被告の妹が公判で語った言葉が話題に...",
            label_visibility="collapsed",
            key="contents_input"
        )

    # 生成ボタン
    if st.button("生成する", type="primary", use_container_width=True):
        # バリデーション
        if not st.session_state.get('api_key'):
            st.error("サイドバーでClaude APIキーを入力してください")
        elif not urls_text or not contents_text:
            st.error("URLとツイート内容を入力してください")
        else:
            # URLと内容を分割
            urls = [url.strip() for url in urls_text.strip().split('\n') if url.strip()]
            contents = [content.strip() for content in contents_text.strip().split('\n') if content.strip()]
            
            if len(urls) != len(contents):
                st.error(f"URLとツイート内容の数が一致しません（URL: {len(urls)}件、内容: {len(contents)}件）")
            else:
                # 生成処理
                results = []
                progress_bar = st.progress(0)
                status_text = st.empty()
                
                for i, (url, content) in enumerate(zip(urls, contents)):
                    status_text.text(f"生成中... {i+1}/{len(urls)}")
                    
                    patterns, error = generate_repost_patterns(
                        content, 
                        st.session_state.api_key,
                        st.session_state.current_prompt
                    )
                    
                    if error:
                        st.error(f"エラー（{i+1}件目）: {error}")
                        break
                    
                    results.append({
                        "url": url,
                        "content": content,
                        "patterns": patterns
                    })
                    
                    progress_bar.progress((i + 1) / len(urls))
                
                # 完了
                if len(results) == len(urls):
                    status_text.text(f"✓ 生成完了！（{len(results)}件）")
                    
                    # スプレッドシート作成
                    excel_data = create_spreadsheet(results)
                    
                    # ダウンロードボタン
                    st.download_button(
                        label="📥 スプレッドシートをダウンロード",
                        data=excel_data,
                        file_name="引用リポスト案.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                    
                    st.success("スプレッドシートをダウンロードしてください！")

# タブ2: プロンプト設定
with tab2:
    st.markdown("### 現在のプロンプト")
    st.info("ここで編集したプロンプトが生成時に使用されます")
    
    # プロンプト編集エリア
    edited_prompt = st.text_area(
        "プロンプトを編集",
        value=st.session_state.current_prompt,
        height=400,
        help="このプロンプトで生成されます"
    )
    
    col1, col2 = st.columns(2)
    with col1:
        if st.button("💾 変更を保存", use_container_width=True, type="primary"):
            st.session_state.current_prompt = edited_prompt
            st.success("✓ プロンプトを更新しました")
    
    with col2:
        if st.button("🔄 デフォルトに戻す", use_container_width=True):
            st.session_state.current_prompt = SYSTEM_PROMPT
            st.success("✓ デフォルトに戻しました")
            st.rerun()
    
    st.markdown("---")
    
    # AI相談セクション
    st.markdown("### 🤖 AI相談")
    st.info("現在のプロンプトに対する改善案をAIに相談できます")
    
    consultation = st.text_area(
        "改善したい点を入力",
        placeholder="例:\n- もっとフランクな感じにしたい\n- 批判系が攻撃的すぎる\n- 固有名詞をもっと強調したい",
        height=120
    )
    
    if st.button("🤖 AIに改善案を相談", use_container_width=True, type="primary"):
        if not st.session_state.get('api_key'):
            st.error("サイドバーでAPIキーを入力してください")
        elif not consultation:
            st.warning("相談内容を入力してください")
        else:
            with st.spinner("AIが改善案を考えています..."):
                try:
                    client = anthropic.Anthropic(api_key=st.session_state.api_key)
                    
                    message = client.messages.create(
                        model="claude-sonnet-4-20250514",
                        max_tokens=3000,
                        messages=[
                            {
                                "role": "user",
                                "content": f"""以下のプロンプトに対する改善案を提案してください。

【現在のプロンプト】
{st.session_state.current_prompt}

【改善要望】
{consultation}

【指示】
1. 改善版のプロンプト全文を提示してください
2. どこをどう変更したか、簡潔に説明してください

改善版プロンプトは```で囲んで提示してください。"""
                            }
                        ]
                    )
                    
                    response = message.content[0].text
                    st.session_state.ai_suggestion = response
                    st.success("✓ 改善案を取得しました")
                    st.rerun()
                    
                except Exception as e:
                    st.error(f"エラー: {str(e)}")
    
    # 改善案を表示
    if st.session_state.ai_suggestion:
        st.markdown("---")
        st.markdown("### 📋 改善案")
        st.markdown(st.session_state.ai_suggestion)
        
        col1, col2 = st.columns(2)
        with col1:
            if st.button("✅ この改善案を採用", use_container_width=True, type="primary"):
                # ```で囲まれた部分を抽出
                match = re.search(r'```(?:.*?\n)?(.*?)```', st.session_state.ai_suggestion, re.DOTALL)
                if match:
                    new_prompt = match.group(1).strip()
                    st.session_state.current_prompt = new_prompt
                    st.session_state.ai_suggestion = None
                    st.success("✓ 改善案を採用しました")
                    st.rerun()
                else:
                    st.error("改善案のフォーマットが正しくありません")
        
        with col2:
            if st.button("❌ 改善案を破棄", use_container_width=True):
                st.session_state.ai_suggestion = None
                st.rerun()

# サイドバー: APIキー入力のみ
with st.sidebar:
    st.header("設定")
    api_key = st.text_input(
        "Claude APIキー",
        type="password",
        help="https://console.anthropic.com でAPIキーを取得"
    )
    
    # セッション状態に保存
    if api_key:
        st.session_state.api_key = api_key
    
    st.markdown("---")
    st.markdown("""
    ### 注意事項
    - APIキーは保存されません
    - 生成には数秒〜数十秒かかります
    - 1回の生成で約$0.01〜0.05のコスト
    - AI相談も同様にコストがかかります
    """)

# フッター
st.markdown("---")
st.markdown("""
<div style='text-align: center; color: gray; font-size: 0.8em;'>
生成された文章は確認の上、ご利用ください。<br>
インプ稼ぎ目的の場合、固有名詞とバズワードが含まれているか確認してください。
</div>
""", unsafe_allow_html=True)
