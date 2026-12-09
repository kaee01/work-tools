Excel抽出ツール 使い方


Excelファイルを選ぶと、指定シートの「項目の列」を上から走査し、
値がある行について、指定した列の値をテキストファイルに出力します。
データが始まった後、項目の列が空の行が出たら読み終わります。

出力形式： 行番 | 列の値 | 列の値 |...
出力先： 選んだExcelと同じフォルダに「元のファイル名_抽出.txt」


ExcelExtract.bas を Excel の標準モジュールに取り込むか、
ExcelExtract-utf8.txt の内容を標準モジュールに貼り付けてください。
（貼り付ける方式なら文字コードは気にしなくてOKです）


マクロ ExtractToText を実行し、抽出したいExcelファイルを選ぶだけです。

（コードの冒頭「設定」の部分だけ）
・SHEET_NAME … シート名
・ITEM_COL … 項目の列の番号（A列=1, B列=2, C列=3...）
　この列で「値がある行か」「空行で終わるか」を判定します
・TARGET_COLS … 抽出する列の番号をカンマ区切りで並べたもの
　増やす時は番号を追加、減らす時は番号を消します
　例："2,3,4" は B列・C列・D列


sample-data.xlsx を選んで実行し、できた sample-data_抽出.txt が
sample-expected.txt と同じ内容ならOKです。
（sample-data.xlsx の6行目は、空行の後にあるので抽出されません）


・ExcelExtract.bas は Shift_JIS 形式です（Excelに取り込む用）
・ExcelExtract-utf8.txt は UTF-8 形式です（読む・コピペ用）
・出力されるテキストは Shift_JIS で保存されます
