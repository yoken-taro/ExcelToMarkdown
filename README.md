# Excel → Markdown 変換アプリ

複数シート構成のExcel(.xlsx)をMarkdown(.md)に変換するWindowsデスクトップアプリです。

## 必要環境

- Python 3.x
- Windows

## セットアップ

```
pip install -r requirements.txt
```

## 起動方法

```
cd C:\ConvertToMD
python main.py
```

## 使い方

1. 「参照...」ボタンで変換したいExcelファイル(.xlsx)を選択
2. 必要に応じて出力先フォルダを指定（空欄の場合は入力ファイルと同じフォルダに出力）
3. 「変換」ボタンをクリック
4. 変換完了後、「出力ファイルを開く」ボタンで生成されたMarkdownファイルを確認
