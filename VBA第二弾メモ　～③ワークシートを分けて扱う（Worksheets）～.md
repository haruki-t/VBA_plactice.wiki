## ワークシートを扱う「Worksheets」オブジェクト

```Worksheets("受注一覧").Range("B2").Value = 100```

- **ワークシート名を指定する（省略すると現在アクティブなシートが指定される）**

### ワークシートから別のワークシートへ値を入れる例
#### コードを改行するには「 _ 」（アンダーバー）を入れる

```
Worksheets("請求書").Range("A1").Value _
	= Worksheets("受注一覧").Range("A2").Value
```

### サンプル①（Worksheetsでシートを指定する）

```
Sub Seikyusyosakusei()

    '請求書のタイトル行を取得する
    Dim r As Integer
    r = Worksheets("請求書").Range("B8").Row

    '請求書へ受注データを書き写す
    Dim LASTROW As Integer
    LASTROW = Cells(Rows.Count, 2).End(xlUp).Row

    Dim i As Integer
    For i = 3 To LASTROW
        If Worksheets("受注一覧").Range("B" & i).Value = "hogehoge商事" Then
            r = r + 1
            Worksheets("請求書").Range("B" & r & ":" & "E" & r).Value = Worksheets("受注一覧").Range("C" & i & ":" & "F" & i).Value
        End If
    Next

    
End Sub
Sub 請求書シートクリア()
    
    Dim LASTROW As Integer
        
        LASTROW = Cells(Rows.Count, 5).End(xlUp).Row
    
    Worksheets("請求書").Range("B9:" & "M" & LASTROW).Value = ""
End Sub
```

### サンプル②（If文で「受注一覧」シートのセルの値と「操作パネル」シートが一緒だったら「請求書」に記載＋「請求書」シートをアクティブにする）

```
    '請求書のタイトル行を取得する
    Dim r As Integer
    r = Worksheets("請求書").Range("B8").Row

    '操作パネルから請求書へ宛名を移す
    Worksheets("請求書").Range("B4").Value = Worksheets("操作パネル").Range("B4").Value

    '請求書へ受注データを書き写す
    Dim LASTROW As Integer
    LASTROW = Worksheets("受注一覧").Cells(Rows.Count, 2).End(xlUp).Row

    Dim i As Integer
    For i = 3 To LASTROW
        If Worksheets("受注一覧").Range("B" & i).Value = Worksheets("操作パネル").Range("B4").Value Then
            r = r + 1
            Worksheets("請求書").Range("B" & r & ":" & "E" & r).Value = Worksheets("受注一覧").Range("C" & i & ":" & "F" & i).Value
            
        End If
    Next
    
    Worksheets("請求書").Activate
    
End Sub
```

## その他のWorksheetsオブジェクトの主なプロパティ・メソッド一覧

| プロパティ名 | 概要 | 記載例 |
| ---- | --- | --- |
| Name | ワークシート名 | MsgBox Worksheets(1).Name	'1番目のシート名を出力 |
| Visible | 表示するかどうか | Worksheets("請求書").Visible = False	'Trueにすると再表示 |

| メソッド名 | 概要 | 記載例 |
| ---- | --- | --- |
| Add | シートを追加 | Worksheets.Add after:=Worksheets("請求書") |
| Copy | コピー | Worksheets("受注一覧").Copy after:=Worksheets("請求書") |
| Delete | 削除 | Worksheets("受注一覧").Delete |
| Move | 移動 | Worksheets.("受注一覧").Move after:=Worksheets("請求書") |
| Activate | 操作対象にする | Worksheets("請求書").Activate |
