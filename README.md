# ExFlow – Excel業務自動化エンジン

## 概要
**ExFlow** は、定型的なExcel業務を自動化するための共通エンジンです。  
作業内容をYAMLファイルで定義し、共通エンジンが順次実行します。  
Excelを開かずに高速処理（ヘッドレス）し、ピボット更新など必要時のみExcelを起動します。

---

## 動作要件
- **Python** 3.9 以上（Windows推奨）  
- **Microsoft Excel**（ピボット更新など `xlwings` 利用時のみ必要）  
- **主要依存ライブラリ**: pandas / openpyxl / xlwings / pyyaml

---

## 推奨アーキテクチャ
| レイヤー | 役割 |
|-----------|------|
| **jobs/** | YAMLで作業手順を定義 |
| **actions/** | 各種アクション（読取・加工・保存など）をモジュール化 |
| **engine.py** | ジョブ定義を読み取り、共通のコンテキストで実行 |
| **main.py** | CLI実行エントリポイント（dry-run対応） |

---

## ディレクトリ構成
```
ExFlow/
├─ engine.py
├─ main.py
├─ actions/
│   ├─ __init__.py
│   ├─ tables.py
│   └─ excel_ops.py
├─ jobs/
│   └─ sales_monthly.yaml
├─ data/
├─ tmpl/
├─ out/
├─ logs/
├─ requirements.txt
├─ doc/
└─ README.md
```

---

## 使用方法
1. 依存関係をインストール  
   ```bash
   pip install -r requirements.txt
   ```

2. ジョブを実行  
   ```bash
   python main.py jobs/sales_monthly.yaml
   ```
   
   Windowsの場合は「pip」がPythonに関連付けられていない環境もあるため、必要に応じて
   ```bash
   python -m pip install -r requirements.txt
   ```


と指定すると確実です。

3. dry-run（実際に処理せず内容確認）  
   ```bash
   python main.py jobs/sales_monthly.yaml --dry-run
   ```

---

## 主なアクション
| アクション | 機能概要 |
|-------------|-----------|
| `read_table` | CSV/XLSXを読み込む |
| `filter_rows` | 条件式で抽出 |
| `delete_rows` | 条件に一致する行を削除 |
| `copy_to_workbook` | 既存テンプレに値を貼り付け |
| `pivot_refresh` | Excelピボットキャッシュ更新 |
| `save_as` | ファイル保存 |
| `rename_file` | ファイル名変更 |

---

## ライセンス
**MIT License + 使用時連絡条件付き**

```
MIT License

Copyright (c) 2025 ExFlow Authors

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, subject to the following conditions:

1. 本ソフトウェアを業務利用・再配布・改変して使用する場合は、
   事前または事後に作成者へ連絡を行うこと。
   （連絡先はREADMEまたは配布元に記載）

2. 上記の著作権表示および本許諾表示を
   すべての複製または主要部分に記載すること。

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT.
IN NO EVENT SHALL THE AUTHORS BE LIABLE FOR ANY CLAIM, DAMAGES OR
OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE,
ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE
OR OTHER DEALINGS IN THE SOFTWARE.
```

---

## その他
- ピボットやグラフの再計算が必要な場合のみExcelを起動。  
- 新しいアクションは `actions/` に関数追加＋`registry` 登録で拡張可能。  
- 新しい作業は `jobs/` にYAMLを1本追加するだけで自動実行可能。  
- ログは `logs/` に日付単位で出力。

---
