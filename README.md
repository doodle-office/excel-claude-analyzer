# Excel分析アシスタント powered by Claude API

Claude APIを使ってExcelデータを自動分析するツールです。

## 📋 概要

Excelファイルをアップロードするだけで、AIが自動でデータを分析し、ビジネス視点での洞察を提供します。

### 主な機能

- ✅ Excelファイルの自動分析
- ✅ データの特徴抽出
- ✅ 異常値・パターンの検出
- ✅ ビジネス上の示唆提供
- ✅ 推奨される追加分析の提案
- ✅ Web UI（Streamlit版）とコマンドライン版を用意

## 🚀 クイックスタート

### 1. 必要なライブラリのインストール

```bash
pip install anthropic pandas openpyxl streamlit
```

### 2. Claude APIキーの取得

1. [Anthropic Console](https://console.anthropic.com/)にアクセス
2. アカウント作成（無料）
3. API Keysから新規キー生成
4. 初回$5チャージ（約750円）

### 3. APIキーの設定

#### Windowsの場合
```cmd
set ANTHROPIC_API_KEY=your_api_key_here
```

#### Mac/Linuxの場合
```bash
export ANTHROPIC_API_KEY=your_api_key_here
```

## 💻 使い方

### 方法1: Web版（Streamlit）- 推奨

```bash
streamlit run excel_analyzer_app.py
```

ブラウザで `http://localhost:8501` が自動的に開きます。

**操作手順：**
1. サイドバーでAPIキーを入力
2. Excelファイルをアップロード
3. 「Claude AIで分析する」ボタンをクリック
4. 分析結果を確認・ダウンロード

### 方法2: コマンドライン版

```bash
python excel_analyzer_simple.py sales_data.xlsx
```

分析結果は `analysis_sales_data.txt` として保存されます。

## 📊 分析できるデータ

- **売上データ**: 月別推移、商品別売上、異常値検出
- **顧客データ**: 属性分析、セグメント傾向
- **在庫データ**: 回転率、滞留在庫の特定
- **アンケート結果**: 回答傾向、相関関係
- **その他**: 数値データを含むあらゆるExcelファイル

## 💰 コスト

### 料金目安

1回の分析: **約0.5円**
- 月100ファイル分析: 約50円
- 月1,000ファイル分析: 約500円

### 詳細料金（2025年1月時点）

Claude Sonnet 4:
- 入力: $3 per million tokens
- 出力: $15 per million tokens

通常のExcelファイル（100行程度）の分析で約3,000トークン使用します。

## 📁 ファイル構成

```
.
├── excel_analyzer_app.py          # Streamlit版（Web UI）
├── excel_analyzer_simple.py       # コマンドライン版
├── excel_claude_article.md        # ブログ記事（Markdown）
└── README.md                       # このファイル
```

## 🔧 動作環境

- Python 3.8以上
- Windows / Mac / Linux

### 必要なライブラリ

```
anthropic>=0.39.0
pandas>=2.0.0
openpyxl>=3.1.0
streamlit>=1.38.0
```

## ⚠️ 注意事項

### セキュリティ

- APIキーは**絶対に**他人と共有しないでください
- APIキーをGitHubなどに公開しないでください
- 機密情報を含むファイルは、社内規定を確認してから使用してください

### データ取り扱い

- Anthropic APIにデータが送信されますが、学習には使用されません（商用プラン）
- 重要な意思決定は、分析結果を参考にしつつ人間が最終判断してください

### 制限事項

- ファイルサイズ: 10MB以下を推奨
- 行数: 10,000行以下を推奨（大きいファイルはコスト増）
- 対応形式: .xlsx, .xls, .csv

## 🐛 トラブルシューティング

### エラー: "APIキーが無効です"

→ APIキーを確認してください。スペースや改行が入っていないか確認。

### エラー: "レート制限に達しました"

→ しばらく（数分）待ってから再試行してください。

### ファイル読み込みエラー

→ ファイルが破損していないか、正しい形式かを確認してください。

### Streamlitが起動しない

→ `pip install --upgrade streamlit` で最新版に更新してください。

## 📚 参考リンク

- [Claude API公式ドキュメント](https://docs.anthropic.com/)
- [Anthropic Console](https://console.anthropic.com/)
- [Streamlit公式サイト](https://streamlit.io/)
- [pandas公式ドキュメント](https://pandas.pydata.org/)

## 📝 ライセンス

このプロジェクトはMITライセンスの下で公開されています。

## 🤝 貢献

バグ報告や機能追加の提案は、GitHubのIssuesまでお願いします。

## 📧 お問い合わせ

質問や要望は以下まで：
- ブログ: https://doodle-office.work
- Twitter: @your_twitter_handle

---

**2025年1月作成 | doodle-office.work**
