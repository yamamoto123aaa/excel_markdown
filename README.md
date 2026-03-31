# excel_markdown

Excel設計資料（複数シート・セル結合対応）をMarkdownに一括変換するツールです。  
Dify等のRAGにドキュメントを取り込む前処理として使用できます。

## 特徴

- 同じフォルダ内の `.xlsx` / `.xls` を一括変換
- 複数シート対応（シートごとにセクション分割）
- セル結合を展開して値を補完
- ファイル名・シート数などのメタデータを冒頭に出力
- PyInstallerによるexe化対応

## 出力イメージ

```markdown
# 設計書

- ファイル名: 設計書.xlsx
- ファイルパス: /path/to/設計書.xlsx
- シート数: 2
- シート一覧: テーブル定義書, API仕様書

---

## テーブル定義書

テーブル名  カラム名  データ型  説明
users  id  BIGINT  ユーザーID

---

## API仕様書

エンドポイント  メソッド  説明
/api/users  GET  ユーザー一覧取得
```

## 使い方

### Python で実行

```bash
pip install -r requirements.txt
python excel_to_markdown.py
```

スクリプトと同じフォルダにある全Excelファイルが `.md` に変換されます。

### exe化（PyInstaller）

```bash
pip install pyinstaller
pyinstaller --onefile --name excel_to_markdown excel_to_markdown.py
```

`dist/excel_to_markdown`（Mac）または `dist/excel_to_markdown.exe`（Windows）が生成されます。  
exeをExcelファイルと同じフォルダに置いて実行するだけで変換できます。

## 動作環境

- Python 3.8+
- openpyxl

## ライセンス

MIT
