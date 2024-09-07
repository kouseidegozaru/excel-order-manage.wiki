各クラスの概要

# シートアクセサクラスの概要

ワークシートの情報を管理したり、ワークシートへの読み込み、書き込み機能を提供する<br>
頭文字に`Init`がつくメソッドを実行することでこのクラスの機能が使用可能になる<br>
シートへの処理は基本的にこのシートアクセサクラスを介して行う

# 発注入力.xlsx

## DataBaseAccesser.cls

データベースへのクエリの発行を一元管理しているクラス<br>
データベースへのアクセスは必ずこのクラスを通して行う<br>
<br>
クエリの実行は `SqlExecutor.cls` を使用する

## SqlExecutor.cls

データベースへの接続を提供するクラス<br>
`ExecuteSelect` にSQLと、SQL内の`?`を置換するパラメーターを渡す

## HookChange.cls

ワークシートのセルが変更されたかを検知するクラス<br>
`IsChanged`メソッドに変更されたか確認したい範囲を渡す<br>
<br>
`IsIgnore`メソッドに`True`を渡すと`IsChanged`で指定した範囲が「変更された」場合でも<br>
「変更されていない」と判断するようになる<br>
理由としては「変更を検知して更に変更処理を呼び出し、また検知して...」というような連鎖を防ぐため

## SheetAccesser.cls

ワークシートの情報を管理したり、ワークシートへの読み込み、書き込み機能を提供するクラス<br>
他のシートアクセサの抽象クラスとして定義している(vbaには継承が無いので、具象クラスに同名のメソッドを定義して疑似的に継承している)

## OrderSheetAccesser.cls

`SheetAccesser.cls`を継承<br>
シート`発注入力`へのアクセサを提供するクラス<br>
コンストラクタが実行されることですべてのメソッドが使用可能になる

## SearchSheetAccesser.cls

`SheetAccesser.cls`を継承<br>
シート`商品マスターシート`へのアクセサを提供するクラス<br>
コンストラクタが実行されることですべてのメソッドが使用可能になる

## DataSheetAccesser.cls

`SheetAccesser.cls`を継承<br>
発注データを保存するシートへのアクセサを提供するクラス<br>
<br>
次のメソッドをすべて実行することですべてのメソッドが使用可能になる
* `InitStatus`
* `InitNewWorkbook` または `InitOpenWorkbook`
* `InitWorkSheet`

# 発注確認.xlsx

## DataBaseAccesser.cls

発注入力と同様(コードは異なる)

## SqlExecutor.cls

発注入力と同様<br>
<br>
`ExecuteExcelQuery`メソッドは<br>
エクセルのワークシートのテーブル形式のデータに対して<br>
クエリを発行することが出来る

## HookChange.cls

発注入力と同様

## SheetAccesser.cls

発注入力と同様

## LoadSheetAccesser.cls

`SheetAccesser.cls`を継承<br>
シート`発注確認`へのアクセサを提供するクラス<br>
コンストラクタが実行されることですべてのメソッドが使用可能になる

## OrderedDataSheetAccesser.cls

`SheetAccesser.cls`を継承<br>
発注済み商品コードデータを保存するシートへのアクセサを提供するクラス<br>
<br>
次のメソッドをすべて実行することですべてのメソッドが使用可能になる
* `InitStatus`
* `InitNewWorkbook` または `InitOpenWorkbook`
* `InitWorkSheet`


## DataSheetAccesser.cls

発注入力と同様(コードは異なる)

## FileFilter.cls

指定のディレクトリから指定の文字列を含むファイル名のリストを抽出するクラス<br>
`OrFilter`メソッドは`AndFilter`メソッドの結果を引数で受け取ることができる

## FilePropertyManager.cls

発注データファイルと発注済み商品コードデータファイルから<br>
発注日や部門コードなどの情報を取得するクラス<br>
`InitFilePath`を実行することですべてのメソッドが使用可能になる

## UserCodeAccesser.cls

部門コードと担当者コードの紐付けデータファイルを読み込むクラス
