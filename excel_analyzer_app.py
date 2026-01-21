"""
Excel分析アシスタント powered by Claude API
StreamlitでWebアプリ化したバージョン
"""

import streamlit as st
import anthropic
import pandas as pd
import os

# ページ設定
st.set_page_config(
    page_title="Excel分析アシスタント",
    page_icon="📊",
    layout="wide"
)

# タイトル
st.title("📊 Excel分析アシスタント powered by Claude")
st.write("Excelファイルをアップロードすると、AIが自動で分析します")

# サイドバーでAPIキー入力
with st.sidebar:
    st.header("⚙️ 設定")
    api_key = st.text_input(
        "Claude APIキー", 
        type="password",
        help="Anthropic Consoleで取得したAPIキーを入力してください"
    )
    
    st.markdown("---")
    st.markdown("""
    ### 📖 使い方
    1. 左のフォームにAPIキーを入力
    2. Excelファイルをアップロード
    3. 「Claude AIで分析する」ボタンをクリック
    
    ### 📁 対応ファイル形式
    - Excel (.xlsx, .xls)
    - CSV (.csv)
    
    ### 💰 料金について
    - 1回の分析: 約0.5円
    - 月100回でも50円程度
    
    ### 🔗 APIキーの取得
    [Anthropic Console](https://console.anthropic.com/)
    から無料で作成できます（初回$5チャージが必要）
    """)

# メインエリア
uploaded_file = st.file_uploader(
    "📂 Excelファイルを選択してください",
    type=["xlsx", "xls", "csv"],
    help="分析したいExcelファイルまたはCSVファイルをドラッグ&ドロップ"
)

if uploaded_file is not None:
    try:
        # ファイル読み込み
        with st.spinner("ファイルを読み込んでいます..."):
            if uploaded_file.name.endswith('.csv'):
                df = pd.read_csv(uploaded_file)
            else:
                df = pd.read_excel(uploaded_file)
        
        st.success(f"✅ ファイル読み込み完了: {uploaded_file.name}")
        
        # データプレビュー
        st.subheader("📋 データプレビュー")
        st.dataframe(df.head(10), use_container_width=True)
        
        # 基本情報（メトリクス）
        st.subheader("📊 基本情報")
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("総行数", f"{len(df):,}")
        with col2:
            st.metric("列数", len(df.columns))
        with col3:
            st.metric("欠損値", df.isnull().sum().sum())
        with col4:
            memory_usage = df.memory_usage(deep=True).sum() / 1024 / 1024
            st.metric("メモリ使用量", f"{memory_usage:.2f} MB")
        
        # 列情報
        with st.expander("📋 列の詳細情報"):
            col_info = pd.DataFrame({
                '列名': df.columns,
                'データ型': df.dtypes,
                '欠損数': df.isnull().sum(),
                'ユニーク数': df.nunique()
            })
            st.dataframe(col_info, use_container_width=True)
        
        # 統計情報
        with st.expander("📊 統計情報"):
            st.dataframe(df.describe(), use_container_width=True)
        
        # サンプルデータ表示
        with st.expander("🔍 全データ確認"):
            st.dataframe(df, use_container_width=True)
        
        st.markdown("---")
        
        # 分析ボタン
        st.subheader("🤖 AI分析")
        
        analysis_type = st.radio(
            "分析の種類を選択",
            ["標準分析（推奨）", "詳細分析", "簡易分析"],
            horizontal=True,
            help="標準分析: バランスの良い分析 / 詳細分析: より深い洞察 / 簡易分析: 素早く概要把握"
        )
        
        if st.button("🚀 Claude AIで分析を開始", type="primary", use_container_width=True):
            if not api_key:
                st.error("⚠️ サイドバーでAPIキーを入力してください")
            else:
                with st.spinner("🤖 Claude AIが分析中です... しばらくお待ちください"):
                    try:
                        # Claude APIクライアント初期化
                        client = anthropic.Anthropic(api_key=api_key)
                        
                        # データサマリー作成
                        data_summary = f"""
【データ概要】
- ファイル名: {uploaded_file.name}
- 行数: {len(df):,}
- 列数: {len(df.columns)}
- カラム名: {', '.join(df.columns.tolist())}

【各列のデータ型】
{df.dtypes.to_string()}

【統計情報】
{df.describe().to_string()}

【最初の5行】
{df.head().to_string()}

【欠損値の状況】
{df.isnull().sum().to_string()}

【各列のユニーク値数】
{df.nunique().to_string()}
"""
                        
                        # 分析タイプに応じたプロンプト調整
                        if analysis_type == "詳細分析":
                            max_tokens = 3000
                            analysis_depth = "非常に詳細に"
                        elif analysis_type == "簡易分析":
                            max_tokens = 1000
                            analysis_depth = "簡潔に要点のみ"
                        else:
                            max_tokens = 2000
                            analysis_depth = "適度な詳しさで"
                        
                        # Claude APIで分析
                        message = client.messages.create(
                            model="claude-sonnet-4-20250514",
                            max_tokens=max_tokens,
                            messages=[
                                {
                                    "role": "user",
                                    "content": f"""以下のExcelデータを{analysis_depth}分析してください。

{data_summary}

以下の観点で分析レポートを作成してください：

## 1. データ全体の特徴
- このデータは何を表しているか
- 全体的な傾向やパターン
- データの規模感

## 2. 注目すべきポイント
- 異常値や外れ値の有無
- 興味深いパターンや相関関係
- データ品質の問題（欠損値、重複など）

## 3. ビジネス上の示唆
- このデータから読み取れる重要な情報
- 意思決定に役立つ洞察
- アクションにつながる提案

## 4. 推奨される追加分析
- さらに深掘りすべき観点
- 作成すべきグラフや可視化
- 追加で必要なデータ

**実務担当者が読んで、すぐに行動できる実用的な形式でお願いします。**
**マークダウン形式で、見出しや箇条書きを活用して読みやすくしてください。**"""
                                }
                            ]
                        )
                        
                        # 結果表示
                        st.markdown("---")
                        st.subheader("🎯 分析結果レポート")
                        
                        # 分析結果をマークダウンで表示
                        analysis_result = message.content[0].text
                        st.markdown(analysis_result)
                        
                        # 使用トークン数表示
                        st.markdown("---")
                        col1, col2, col3 = st.columns(3)
                        with col1:
                            st.metric("入力トークン", f"{message.usage.input_tokens:,}")
                        with col2:
                            st.metric("出力トークン", f"{message.usage.output_tokens:,}")
                        with col3:
                            # おおよそのコスト計算（Claude Sonnet 4の料金）
                            cost = (message.usage.input_tokens * 3 + message.usage.output_tokens * 15) / 1_000_000
                            st.metric("推定コスト", f"${cost:.4f}")
                        
                        # ダウンロードボタン
                        st.download_button(
                            label="📥 分析結果をダウンロード",
                            data=analysis_result,
                            file_name=f"analysis_{uploaded_file.name.split('.')[0]}.md",
                            mime="text/markdown"
                        )
                        
                        # 成功メッセージ
                        st.success("✅ 分析完了！上記の結果を参考に、さらなる分析を進めてください。")
                        
                    except anthropic.AuthenticationError:
                        st.error("❌ APIキーが無効です。正しいキーを入力してください。")
                    except anthropic.RateLimitError:
                        st.error("❌ レート制限に達しました。しばらく待ってから再試行してください。")
                    except Exception as e:
                        st.error(f"❌ エラーが発生しました: {str(e)}")
                        st.info("💡 エラーが続く場合は、APIキーやファイル形式を確認してください。")
        
    except Exception as e:
        st.error(f"❌ ファイル読み込みエラー: {str(e)}")
        st.info("""
        💡 以下を確認してください：
        - ファイルが破損していないか
        - 適切な形式（.xlsx, .xls, .csv）か
        - ファイルサイズが大きすぎないか（推奨: 10MB以下）
        """)

else:
    # 初期表示（ファイル未選択時）
    st.info("👆 まずはExcelファイルをアップロードしてください")
    
    # デモ用の説明
    st.markdown("""
    ## 💡 このツールでできること
    
    ### 📊 自動分析
    - データの特徴を自動で把握
    - 異常値や注目ポイントの検出
    - ビジネス視点での洞察提供
    
    ### 🎯 活用例
    
    **売上データ分析**
    - 月別・商品別の売上傾向
    - 異常値の検出
    - 売上予測のヒント
    
    **顧客データ分析**
    - 顧客属性の分布
    - セグメント別の特徴
    - 優良顧客の傾向
    
    **在庫データ分析**
    - 在庫回転率
    - 滞留在庫の特定
    - 発注タイミングの提案
    
    **アンケート分析**
    - 回答傾向の把握
    - 相関関係の発見
    - 改善ポイントの提案
    
    ---
    
    ## 🚀 使い方は簡単3ステップ
    
    1. **APIキーを取得**（初回のみ）
       - [Anthropic Console](https://console.anthropic.com/)にアクセス
       - アカウント作成（無料）
       - $5チャージでスタート
    
    2. **ファイルをアップロード**
       - Excel形式（.xlsx, .xls）またはCSV
       - サイズは10MB以下を推奨
    
    3. **分析ボタンをクリック**
       - 約10〜30秒で完了
       - 結果はダウンロード可能
    
    ---
    
    ## 📝 利用上の注意
    
    - 機密情報を含むファイルは、社内規定を確認してから使用してください
    - 分析結果はあくまで参考情報です。重要な意思決定は人間が最終判断してください
    - APIキーは絶対に他人と共有しないでください
    
    ---
    
    **まずは手元のExcelファイルで試してみましょう！** 🎉
    """)

# フッター
st.markdown("---")
st.markdown("""
<div style='text-align: center; color: #666;'>
    <p>Powered by <a href='https://www.anthropic.com/' target='_blank'>Claude API</a> | 
    Built with <a href='https://streamlit.io/' target='_blank'>Streamlit</a></p>
    <p>© 2025 doodle-office.work</p>
</div>
""", unsafe_allow_html=True)
