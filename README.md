# CSV Report Auto

CSVファイルを読み込んで集計し、PDFとExcelのレポートを自動生成してNotionに保存するPythonツール。

## 効果
レポート作成 手作業2時間/回 → 自動30秒（98%削減）

## 機能
- CSV/Excelファイルの読み込み・集計（pandas）
- PDF自動生成（fpdf2）
- Excelレポート自動生成（openpyxl）
- Notion Database への自動保存
- メール添付自動送信（任意）

## セットアップ

```bash
pip install -r requirements.txt
```

`.env` ファイルを作成：
```
NOTION_TOKEN=ntn_xxxxx
NOTION_DATABASE_ID=xxxxx
GMAIL_USER=your@gmail.com
GMAIL_APP_PASSWORD=xxxx
REPORT_EMAIL=recipient@example.com
```

## 実行

```bash
python main.py data/input/sample.csv
```

出力先: `data/output/`

## 対応ユースケース
- 売上・在庫データの自動集計レポート
- 業務ログの週次サマリー自動生成
- データ分析結果のPDF書き出し＋関係者自動送信

## 技術スタック
Python 3.11+ / pandas / openpyxl / fpdf2 / notion-client / python-dotenv
