# Claude APIでExcelデータ分析を自動化してみた【Python × Excel実務術】

## はじめに

Excelでのデータ分析、毎回同じような作業の繰り返しになっていませんか？

「このデータ、どう読み解けばいいんだろう...」
「上司に報告する前に、データの特徴を把握したい」
「グラフを作る前に、傾向を確認したい」

そんな時、AIに分析を手伝ってもらえたら便利ですよね。

今回は、Anthropic社の「Claude API」を使って、Excelデータ分析を自動化する方法を紹介します。

### なぜClaude APIなのか？

ChatGPTも良いですが、Claude APIには以下の特徴があります：

- **長文理解が得意**：大量のデータも正確に処理
- **分析的な回答**：ビジネス視点での洞察を提供
- **API利用が柔軟**：独自ツールに組み込みやすい

実際に試してみたところ、Excelデータの分析において非常に実用的でした。

## 今回作るもの

Excelファイルをアップロードすると、Claude APIが自動でデータを分析してくれるツールを作ります。

**機能：**
- Excelファイルの読み込み
- データの基本統計量の取得
- Claude APIによる分析レポート生成
- Web UIで簡単操作（Streamlit使用）

**所要時間：** 実装30分、記事執筆含めて2〜3時間

## 環境構築

### 必要なライブラリ

```bash
pip install anthropic pandas openpyxl streamlit
```

### Claude APIキーの取得

1. [Anthropic Console](https://console.anthropic.com/)にアクセス
2. アカウント作成（メールアドレスのみ）
3. API Keysから新規キー生成
4. 初回$5チャージ（約750円）で開始可能

**重要：** APIキーは絶対に公開しないこと！

## 実装：ステップ1 - 基本的なデータ分析

まずはコマンドライン版から作ります。

```python
import anthropic
import pandas as pd
import os

# Claude APIクライアント初期化
client = anthropic.Anthropic(
    api_key=os.environ.get("ANTHROPIC_API_KEY")  # 環境変数から取得
)

def analyze_excel_basic(file_path):
    """Excelファイルを読み込んで基本分析"""
    
    # Excelファイル読み込み
    df = pd.read_excel(file_path)
    
    # データの基本情報を取得
    data_summary = f"""
【データ概要】
- 行数: {len(df)}
- 列数: {len(df.columns)}
- カラム名: {', '.join(df.columns.tolist())}

【各列の統計情報】
{df.describe().to_string()}

【最初の5行】
{df.head().to_string()}

【欠損値の状況】
{df.isnull().sum().to_string()}
"""
    
    return df, data_summary

def get_claude_analysis(data_summary):
    """Claude APIでデータ分析"""
    
    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=2000,
        messages=[
            {
                "role": "user",
                "content": f"""以下のExcelデータを分析してください。

{data_summary}

以下の観点で分析レポートを作成してください：
1. データ全体の特徴
2. 注目すべきポイント（異常値、傾向など）
3. ビジネス上の示唆
4. 推奨される追加分析

分かりやすく、実務で使える形でお願いします。"""
            }
        ]
    )
    
    return message.content[0].text

# 実行例
if __name__ == "__main__":
    # Excelファイルを分析
    df, summary = analyze_excel_basic("sample_data.xlsx")
    
    print("=" * 50)
    print("データサマリー")
    print("=" * 50)
    print(summary)
    
    print("\n" + "=" * 50)
    print("Claude APIによる分析結果")
    print("=" * 50)
    
    analysis = get_claude_analysis(summary)
    print(analysis)
```

### 使用上の注意

**APIキーの設定方法：**

```bash
# Windowsの場合
set ANTHROPIC_API_KEY=your_api_key_here

# Mac/Linuxの場合
export ANTHROPIC_API_KEY=your_api_key_here
```

## 実装：ステップ2 - Web UI化（Streamlit）

次に、誰でも使えるようにWeb UIを作ります。

```python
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
    st.header("設定")
    api_key = st.text_input(
        "Claude APIキー", 
        type="password",
        help="Anthropic Consoleで取得したAPIキーを入力"
    )
    
    st.markdown("---")
    st.markdown("""
    ### 使い方
    1. APIキーを入力
    2. Excelファイルをアップロード
    3. 分析ボタンをクリック
    
    ### 対応ファイル
    - .xlsx
    - .xls
    - CSV
    """)

# メインエリア
uploaded_file = st.file_uploader(
    "Excelファイルを選択してください",
    type=["xlsx", "xls", "csv"]
)

if uploaded_file is not None:
    try:
        # ファイル読み込み
        if uploaded_file.name.endswith('.csv'):
            df = pd.read_csv(uploaded_file)
        else:
            df = pd.read_excel(uploaded_file)
        
        # データプレビュー
        st.subheader("📋 データプレビュー")
        st.dataframe(df.head(10), use_container_width=True)
        
        # 基本情報
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("行数", f"{len(df):,}")
        with col2:
            st.metric("列数", len(df.columns))
        with col3:
            st.metric("欠損値", df.isnull().sum().sum())
        
        # 統計情報
        with st.expander("📊 統計情報を見る"):
            st.dataframe(df.describe(), use_container_width=True)
        
        # 分析ボタン
        if st.button("🤖 Claude AIで分析する", type="primary"):
            if not api_key:
                st.error("⚠️ サイドバーでAPIキーを入力してください")
            else:
                with st.spinner("分析中... ☕️"):
                    try:
                        # Claude APIクライアント初期化
                        client = anthropic.Anthropic(api_key=api_key)
                        
                        # データサマリー作成
                        data_summary = f"""
【データ概要】
- ファイル名: {uploaded_file.name}
- 行数: {len(df)}
- 列数: {len(df.columns)}
- カラム名: {', '.join(df.columns.tolist())}

【各列の統計情報】
{df.describe().to_string()}

【最初の5行】
{df.head().to_string()}

【データ型】
{df.dtypes.to_string()}

【欠損値】
{df.isnull().sum().to_string()}
"""
                        
                        # Claude APIで分析
                        message = client.messages.create(
                            model="claude-sonnet-4-20250514",
                            max_tokens=2000,
                            messages=[
                                {
                                    "role": "user",
                                    "content": f"""以下のExcelデータを分析してください。

{data_summary}

以下の観点で分析レポートを作成してください：

1. **データ全体の特徴**
   - どんなデータか
   - 全体的な傾向

2. **注目すべきポイント**
   - 異常値や外れ値
   - 興味深いパターン
   - データ品質の問題

3. **ビジネス上の示唆**
   - このデータから読み取れること
   - 意思決定に役立つ情報

4. **推奨される追加分析**
   - さらに深掘りすべき点
   - 作成すべきグラフ

実務担当者が読んで、すぐに行動できる形式でお願いします。"""
                                }
                            ]
                        )
                        
                        # 結果表示
                        st.subheader("🎯 分析結果")
                        st.markdown(message.content[0].text)
                        
                        # 成功メッセージ
                        st.success("✅ 分析完了！")
                        
                    except Exception as e:
                        st.error(f"❌ エラーが発生しました: {str(e)}")
        
    except Exception as e:
        st.error(f"❌ ファイル読み込みエラー: {str(e)}")

else:
    # 初期表示
    st.info("👆 Excelファイルをアップロードしてください")
    
    # サンプルデータの説明
    st.markdown("""
    ### 💡 こんな分析ができます
    
    - **売上データ**: 月別推移、商品別売上、異常値検出
    - **顧客データ**: 属性分析、セグメント傾向
    - **在庫データ**: 回転率、滞留在庫の特定
    - **アンケート結果**: 回答傾向、相関関係
    
    まずは手元のExcelファイルで試してみてください！
    """)
```

### Streamlitアプリの起動方法

```bash
streamlit run excel_analyzer.py
```

ブラウザで `http://localhost:8501` が自動的に開きます。

## 実際に使ってみた結果

### テストデータ：月別売上データ

以下のような売上データで試してみました：

| 月 | 売上 | 訪問者数 | 購入率 |
|----|------|----------|--------|
| 1月 | 1,250,000 | 850 | 12.5% |
| 2月 | 980,000 | 720 | 11.8% |
| ... | ... | ... | ... |

### Claudeの分析結果（抜粋）

```
【データ全体の特徴】
月次の売上推移データで、12ヶ月分のデータが記録されています。
平均売上は約120万円で、訪問者数は月平均800名程度です。

【注目すべきポイント】
1. 2月の売上が前後月と比べて約20%低下しています
2. 購入率が12月に15.2%まで上昇（年間最高値）
3. 訪問者数と売上の相関が強い（相関係数0.85）

【ビジネス上の示唆】
- 2月の売上低下は季節要因の可能性
- 12月の高購入率は年末需要を反映
- 訪問者数増加が売上向上に直結

【推奨される追加分析】
1. 前年同月比の比較
2. 曜日別・週別の細かい分析
3. 商品カテゴリ別の売上構成比
```

**感想：** 
データの特徴を的確に捉え、実務で使える洞察を提供してくれました。特に「なぜこの数値なのか」という理由付けが素晴らしいです。

## ChatGPTとの比較

実際に同じデータで両方試してみました：

| 項目 | Claude API | ChatGPT API |
|------|-----------|-------------|
| 分析の深さ | ⭐⭐⭐⭐⭐ | ⭐⭐⭐⭐ |
| ビジネス視点 | ⭐⭐⭐⭐⭐ | ⭐⭐⭐ |
| 回答の構造 | ⭐⭐⭐⭐⭐ | ⭐⭐⭐⭐ |
| 料金（コスパ） | ⭐⭐⭐⭐ | ⭐⭐⭐⭐ |

**個人的な感想：**
- Claude：分析レポートとして完成度が高い
- ChatGPT：対話的で使いやすいが、やや浅い

用途に応じて使い分けるのが良さそうです。

## 実務での活用例

### 1. 週次レポート作成の効率化
毎週のKPIデータをExcelに集約 → Claude APIで自動分析 → 上司への報告資料作成時間が**80%削減**

### 2. データクレンジングの支援
異常値や欠損値をClaudeが自動検出 → 修正箇所が明確に

### 3. 新人教育ツールとして
「このデータ、どう読めばいいですか？」を気軽に質問できる環境

## コストについて

### 実際の費用感

今回のツールで1ファイル分析した場合：
- 使用トークン数：約3,000トークン
- 費用：約0.5円

**月100ファイル分析しても50円程度**です。

Claude API料金（2025年1月現在）：
- Claude Sonnet 4: 入力 $3/M tokens,出力 $15/M tokens
- 初回$5チャージで十分実験できます

## 今後の展開予定

このツール、まだまだ改善の余地があります：

### 次回予告：応用編
- **グラフ自動生成機能**の追加
- **複数シート対応**
- **時系列データの予測**
- **VBAマクロの代替**として活用

読者の反応次第で、続編を書いていきます！

## まとめ

Claude APIを使えば、Excelデータ分析が驚くほど効率化できます。

**メリット：**
✅ データの特徴を自動で把握
✅ ビジネス視点での洞察が得られる
✅ 実装が簡単（Python基礎知識でOK）
✅ コストが安い（月数十円〜）

**こんな人におすすめ：**
- データ分析に時間がかかっている人
- Excelデータの読み方に迷う人
- 効率化ツールを自作したい人

ぜひ、あなたの業務でも試してみてください！

---

## 補足：サンプルコードとデータ

記事で使用したコードとサンプルデータは、以下からダウンロードできます：
（※実際の記事公開時にGitHubリンクなど追加）

### 参考リンク
- [Claude API公式ドキュメント](https://docs.anthropic.com/)
- [Anthropic Console（APIキー取得）](https://console.anthropic.com/)
- [Streamlit公式サイト](https://streamlit.io/)

---

**質問・感想はコメント欄かTwitterでお待ちしています！**

次回は「Claude APIでExcel業務を完全自動化」を予定しています。お楽しみに！

#Excel #Python #Claude #AI #業務効率化 #データ分析
