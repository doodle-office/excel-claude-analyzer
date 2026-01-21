"""
Excel分析ツール - コマンドライン版
Claude APIを使ってExcelファイルを分析するシンプルなスクリプト

使い方:
  python excel_analyzer_simple.py sample.xlsx
"""

import sys
import anthropic
import pandas as pd
import os
from pathlib import Path

def analyze_excel(file_path, api_key=None):
    """
    Excelファイルを読み込んでClaude APIで分析
    
    Args:
        file_path: Excelファイルのパス
        api_key: Claude APIキー（Noneの場合は環境変数から取得）
    """
    
    # APIキーの取得
    if api_key is None:
        api_key = os.environ.get("ANTHROPIC_API_KEY")
        if not api_key:
            print("❌ エラー: APIキーが設定されていません")
            print("環境変数 ANTHROPIC_API_KEY を設定するか、引数で渡してください")
            return
    
    # ファイルの存在確認
    if not Path(file_path).exists():
        print(f"❌ エラー: ファイルが見つかりません: {file_path}")
        return
    
    print(f"📂 ファイル読み込み中: {file_path}")
    
    try:
        # Excelファイル読み込み
        if file_path.endswith('.csv'):
            df = pd.read_csv(file_path)
        else:
            df = pd.read_excel(file_path)
        
        print(f"✅ 読み込み完了: {len(df)}行 × {len(df.columns)}列")
        print()
        
    except Exception as e:
        print(f"❌ ファイル読み込みエラー: {e}")
        return
    
    # データサマリーの作成
    print("=" * 60)
    print("データ概要")
    print("=" * 60)
    
    data_summary = f"""
【基本情報】
- ファイル名: {Path(file_path).name}
- 行数: {len(df):,}
- 列数: {len(df.columns)}
- カラム名: {', '.join(df.columns.tolist())}

【データ型】
{df.dtypes.to_string()}

【統計情報】
{df.describe().to_string()}

【最初の5行】
{df.head().to_string()}

【欠損値】
{df.isnull().sum().to_string()}

【各列のユニーク値数】
{df.nunique().to_string()}
"""
    
    print(data_summary)
    print()
    
    # Claude APIで分析
    print("=" * 60)
    print("🤖 Claude APIで分析中...")
    print("=" * 60)
    
    try:
        client = anthropic.Anthropic(api_key=api_key)
        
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
   - このデータは何を表しているか
   - 全体的な傾向

2. 注目すべきポイント
   - 異常値や外れ値
   - 興味深いパターン
   - データ品質の問題

3. ビジネス上の示唆
   - このデータから読み取れること
   - 意思決定に役立つ情報

4. 推奨される追加分析
   - さらに深掘りすべき点
   - 作成すべきグラフ

実務担当者が読んで、すぐに行動できる形式でお願いします。"""
                }
            ]
        )
        
        print()
        print("=" * 60)
        print("📊 分析結果")
        print("=" * 60)
        print()
        print(message.content[0].text)
        print()
        
        # トークン使用量とコスト
        print("=" * 60)
        print("📈 使用状況")
        print("=" * 60)
        print(f"入力トークン: {message.usage.input_tokens:,}")
        print(f"出力トークン: {message.usage.output_tokens:,}")
        
        # おおよそのコスト（Claude Sonnet 4の料金: $3/M input, $15/M output）
        cost = (message.usage.input_tokens * 3 + message.usage.output_tokens * 15) / 1_000_000
        print(f"推定コスト: ${cost:.4f} (約{cost * 150:.2f}円)")
        print()
        
        # 結果をファイルに保存
        output_file = f"analysis_{Path(file_path).stem}.txt"
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write("=" * 60 + "\n")
            f.write("Excel データ分析レポート\n")
            f.write("=" * 60 + "\n\n")
            f.write(f"分析対象: {Path(file_path).name}\n")
            f.write(f"分析日時: {pd.Timestamp.now()}\n\n")
            f.write("=" * 60 + "\n")
            f.write("データ概要\n")
            f.write("=" * 60 + "\n\n")
            f.write(data_summary)
            f.write("\n\n")
            f.write("=" * 60 + "\n")
            f.write("AI分析結果\n")
            f.write("=" * 60 + "\n\n")
            f.write(message.content[0].text)
        
        print(f"✅ 分析結果を保存しました: {output_file}")
        
    except anthropic.AuthenticationError:
        print("❌ エラー: APIキーが無効です")
    except anthropic.RateLimitError:
        print("❌ エラー: レート制限に達しました。しばらく待ってから再試行してください")
    except Exception as e:
        print(f"❌ エラー: {e}")


def main():
    """メイン処理"""
    
    print("=" * 60)
    print("📊 Excel分析ツール powered by Claude API")
    print("=" * 60)
    print()
    
    # コマンドライン引数のチェック
    if len(sys.argv) < 2:
        print("使い方: python excel_analyzer_simple.py <Excelファイル>")
        print()
        print("例:")
        print("  python excel_analyzer_simple.py sales_data.xlsx")
        print("  python excel_analyzer_simple.py customer_data.csv")
        print()
        print("注意:")
        print("  環境変数 ANTHROPIC_API_KEY が設定されている必要があります")
        print()
        print("  Windowsの場合:")
        print("    set ANTHROPIC_API_KEY=your_api_key")
        print()
        print("  Mac/Linuxの場合:")
        print("    export ANTHROPIC_API_KEY=your_api_key")
        sys.exit(1)
    
    file_path = sys.argv[1]
    
    # 分析実行
    analyze_excel(file_path)


if __name__ == "__main__":
    main()
