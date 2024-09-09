各モジュールの概要

# 発注入力.xlsx

## ButtonEvents.bas

### Decide

`商品マスターシート`の確定ボタンから呼び出される<br>
`商品マスターシート`でチェックされた商品コードを<br>
`発注入力`に反映する<br>
ただし、既に`発注入力`に存在する商品コードは反映しない

### Update

`商品マスターシート`の更新ボタンから呼び出される<br>
部門ごとの商品データを読み込んで表示する<br>
部門コードが入力されていない場合は表示しない

### ClearCheckBoxes

`商品マスターシート`のクリアボタンから呼び出される<br>
`商品マスターシート`の全てのチェックボックスのチェックをはずす

### search

`発注入力`の検索ボタンから呼び出される<br>
`商品マスターシート`をアクティブ化する

### Post

`発注入力`の送信ボタンから呼び出される<br>
数量が合わせ数の倍数になっているかチェック後<br>
`発注入力`の発注データを保存する

## DataStore.bas

### SaveData

`発注入力`の発注データを保存する

### LoadData

対象の部門コード、担当者コード、発注日のデータファイルがあれば<br>
`発注入力`に発注データを読み込む

## DisplayProducts.bas

### DisplayProductsInfo

商品コードが入力された範囲を受け取り<br>
それぞれの行に商品情報を入力する

### WriteRow

`DisplayProductsInfo`を実行した際の行ごとの処理内容<br>
対象の商品コードの商品情報をデータベースから取り出して表示する

### ErrorCellDesign

`DisplayProductsInfo`を実行した際に商品コードが存在しない場合の<br>
セルのデザインを適用する

### DefaultCellDesign

`DisplayProductsInfo`を実行した際に商品コードが存在する場合の<br>
セルのデザインを適用する

### ChangeBackColor

対象のセルの背景色を変更する

### ApplyAmountCalcFormulaToRange

商品コードが入力されている行に仕入額の計算式を入力する

### GetAmountCalcFormula

仕入金額の計算式の文字列を返す<br>
計算式：=IFERROR(入数のセル*数量のセル*単価のセル,0)

## RockEvents

セルの変更の検知が連鎖する問題を解決するためのモジュール<br>
このモジュールでは、変更を無視するか検知するかの**状態のみ**を管理する<br>
<br>
使用方法としてはクラス`HookChange`の`IsIgnore`メソッドにこの状態を入れることで機能する<br>
<br>
なぜこのモジュールがクラス`HookChange`と分けて存在するかというと<br>
状態を管理する変数をモジュールのメンバ変数として定義することで<br>
別の処理からも状態にアクセスすることが可能になるから

### `Let IsIgnoreChangeEvents`

状態へのセッター

### `Get IsIgnoreChangeEvents`

状態へのゲッター

## Share.bas

副作用のない関数を定義している<br>
プロジェクト内のどのスコープからでも使用できる汎用的な関数

### IndexToLetter

数字に対応するアルファベットを返却する<br>
```
1 → A
2 → B
・・・
26 → Z
```

### FilterCollection

コレクションどうしを比べ、重複する値を除外する関数<br>
第一引数のコレクションの中から第二引数のコレクションに<br>
含まれない値をコレクションとして返却する

### IsMultiple

第一引数が第二引数の倍数の場合`True`を返す

### CheckDirectoryAccess

対象のディレクトリにアクセスが可能かチェックする関数<br>
アクセス可能な場合`True`を返す

### RangeToOneDimCollection

rangeで指定した範囲が一行または一列の場合に<br>
一次元のコレクションとして範囲内の値を返却する

### RemoveFirstRow

二次元のコレクションから一行目を削除する

### ArrayToCollection

二次元配列を二次元のコレクションに変換して返却する

## Validations.bas

プロジェクト内で行われる入力値の検査を集約したモジュール

### SetValidations

セルに一括でバリデーションチェックを設定する

### SetBumonCD

セルに入力された部門コードの形式のチェックを<br>
セル自体に対して設定する

### SetUserCD

セルに入力された担当者コードの形式のチェックを<br>
セル自体に対して設定する

### SetDate

セルに入力された発注日の形式のチェックを<br>
セル自体に対して設定する

### IsMatchQty

入力された数量が合わせ数の倍数になっているかをチェックする<br>
合わせ数が0の場合、どの数量でもマッチしていると判断する

### CheckDirPermission

`DataSheetAccesser`の`SaveDirPath`プロパティ(共有フォルダ)のパスにアクセス可能かチェックする関数

### CheckExistsUser

担当者コードが存在するかを動的にチェックする関数<br>
クラス`OrderSheetAccesser`の`userCode`プロパティを参照する際に呼ばれる

### CheckExistsBumon

部門コードが存在するかを動的にチェックする関数<br>
クラス`OrderSheetAccesser`の`bumonCode`プロパティを参照する際に呼ばれる

### CheckDateFormat

発注日の形式が正しいかを動的にチェックする関数<br>
クラス`OrderSheetAccesser`の`targetDate`プロパティを参照する際に呼ばれる

# 発注確認.xlsx

## DeleteDataFile.bas

### DeleteDataFiles

発注日が一か月前の発注データファイルを削除

### DeleteOrderedDataFiles

発注日が一か月前の発注済み商品コードデータファイルを削除

## LoadOrderData.bas

### Loads

データのロード処理を一括で行う

### LoadFileProperty

シート`発注確認`の上部にあるファイル情報を表示する<br>
項目は`担当者名``入力済フラグ``最終更新時間`の三つがある

### LoadData

シート`発注確認`に対象の部門と発注日の発注データを集計して表示する<br>
<br>
処理の流れ
1. それぞれの担当者の発注データを集計せずに書き込む
2. 書き込んだ発注データを`数量`と`仕入金額`以外をグループ化して集計する
3. チェックボックスを追加する
4. 条件付き書式を設定

## OrderedData.bas

発注済みとしてチェックされた商品コードに関する処理

### SaveOrderedData

発注済みとしてチェックされた商品コードを<br>
発注済みの商品コードデータファイルに保存する

### LoadOrderedData

該当の部門と発注日の発注済みの商品コードデータファイルを読み込み<br>
シート`発注確認`の商品コードに該当する場合は、チェックボックスにチェックを付ける

## Share.bas

発注入力.xlsxと同様

### IndexToLetter

発注入力.xlsxと同様

### CheckDirectoryAccess

発注入力.xlsxと同様

### RemoveFirstRow

発注入力.xlsxと同様

### ArrayToCollection

発注入力.xlsxと同様

### RecordsetToCollection

`ADODB.RecordSet`型の値を二次元のコレクションに変換する(ヘッダーは含めない)

## Validations.bas

発注入力.xlsxと同様

### SetValidations

発注入力.xlsxと同様

### SetBumonCD

発注入力.xlsxと同様

### SetDate

発注入力.xlsxと同様

### CheckDirPermission

発注入力.xlsxと同様

### CheckExistsBumon

発注入力.xlsxと同様

### CheckDateFormat

発注入力.xlsxと同様
