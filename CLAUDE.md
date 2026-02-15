# Excel → Markdown 変換アプリ（PySide6）

## プロジェクト概要
複数シート構成のExcel(.xlsx)をMarkdown(.md)に変換するWindowsデスクトップアプリ。
GUIはPySide6（Qt6）で構築する。

## ドキュメント
- `Excel_to_MD_PySide6_requirements.md` — 要件定義
- `Excel_to_MD_PySide6_detail_design.md` — 詳細設計書（画面設計・モジュール設計・処理フロー）

## 技術スタック
- Python 3.x
- PySide6（GUI）
- openpyxl（Excel読み込み）
- pandas, tabulate は**不使用**（openpyxlで直接処理、GFMテーブルは自前生成）

## ファイル構成（予定）
```
ConvertToMD/
├── main.py          # エントリポイント
├── gui.py           # GUI（MainWindowクラス）
├── converter.py     # 変換ロジック
└── requirements.txt # 依存パッケージ
```

## 確定した設計判断
- 日付セル：Excelの表示形式（見たまま）で出力
- 1シート内に空行で区切られた複数テーブルがある場合：別々のテーブルとして分割出力
- MVP段階では同期処理（ワーカースレッド化は将来対応）
- 個別シートでエラーが出た場合：該当シートをスキップして続行
- GUI：上下2分割、720x700px、ログ欄を大きく確保

## 現在のステータス
- [x] 要件定義 完了
- [x] 詳細設計 完了
- [ ] 実装（未着手）

## 開発ルール
- **仕様書先行**: コードの修正・追加を行う前に、必ず先に詳細設計書（`Excel_to_MD_PySide6_detail_design.md`）を修正し、ユーザーの確認を得てから実装に進むこと。仕様書と実装を同時に変更しない。

## ユーザー設定
- 常に日本語で応答する
