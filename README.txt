IT資産・ライセンス 定期棚卸 照合ツール VBAソース

src/vba/  … ツール本体のモジュール（Shift-JIS / CRLF。VBE の [ファイル]→[ファイルのインポート] で取込可）
tools/    … M99_Export.bas（src/vba への一括エクスポート用）

※ ThisWorkbook.cls はインポートすると「クラスモジュール」になるため、
   中身（Workbook_Open）を VBE の ThisWorkbook に貼り付けてください。
