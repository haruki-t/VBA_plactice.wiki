## ループ

### For ～ Next文

```
'iという変数を宣言
Dim i As Integer

'For と To は定型句
For i = 1 To 5
	MsgBox "こんにちは"
	
'Next は、iの値が+1されて、繰り返される（定型句）
Next
```

### For ～ Next文の例文（If文と組み合わせ）

```
サンプル
Sub Seikyunorensyu()
    Dim i As Integer
    Dim r As Integer
    r = Range("J8").Row
    
    For i = 3 To 7
        If Range("B" & i).Value = "hogehoge商事" Then
            r = r + 1
            Range("J" & r & ":" & "M" & r).Value = Range("C" & i & ":" & "F" & i).Value
        End If
    Next
    
End Sub
```

## 最終行の取得
### 方法①～Endモードで入力データを上からたどり、最終行を見つける～

```Range("A1").End(xlDown).Row```

- 「.End」⇒ データのあるEnd（端）に移動する
> xlDown：下方向  
> xlUp  ：上方向  
> xlToLeft：左方向  
> xlToRight：右方向  
- 「.Row」⇒ 行数を返すプロパティ
- 問題点は、**データが1行しかない場合、最大行が返されてしまう**（1048576行目）

**※こちらはあまり使われない**

### 方法②～ファイルの最終行からたどり、最終行を見つける**（よく使われる）**～

```Cells(Rows.Count, 1).End(xlUp).Row```

- **Cells(行番号,列番号)**
> セル範囲を番地で指定する  
> 例：  
> Cells(2,4)なら2行4列・・・セルD2  
> Cells(5,2)なら5行2列・・・セルB5  
- **Rows.Count**
> 行の最大数を返す（1048576行目）

#### サンプル

```
Sub Seikyunorensyu()

    '請求書のタイトル行を取得する
    Dim r As Integer
    r = Range("J8").Row

    '請求書へ受注データを書き写す
'    Dim i As Integer
'    For i = 3 To 7
'        If Range("B" & i).Value = "hogehoge商事" Then
'            r = r + 1
'            Range("J" & r & ":" & "M" & r).Value = Range("C" & i & ":" & "F" & i).Value
'        End If
'    Next
    
    '最終行を取得して、3行目から最終行目まで実行する
    Dim i As Integer
    Dim LASTROW As Integer
    
        LASTROW = Cells(Rows.Count, 2).End(xlUp).Row
    
    For i = 3 To LASTROW
        If Range("B" & i).Value = "hogehoge商事" Then
            r = r + 1
            Range("J" & r & ":" & "M" & r).Value = Range("C" & i & ":" & "F" & i).Value
        End If
    Next

    
End Sub

Sub クリア()
        '元々あったやつ
        'Range("J9:M13").Value = ""
        
    Dim LASTROW As Integer
    
        LASTROW = Cells(Rows.Count, 13).End(xlUp).Row
        
        Range("J9:" & "M" & LASTROW).Value = ""

End Sub
```