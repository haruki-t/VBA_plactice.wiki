- Excelの基本単位は「セル」  
- セルなどの範囲を扱うオブジェクト＝「Range」  
- セル、行、列、1つ以上のセル範囲を含む選択範囲  

●VBAでの記述方法  
例：セルB2  
Range("B2")  
例：2行目  
Range("2")  
例：B列  
Range("B")  
例：セル範囲B2:D3  
Range("B2:D3")  

## オブジェクトとプロパティとメソッド  
-  オブジェクト.プロパティ＝クマ.大きさ または クマ.重さ  
↑プロパティは、「値」  
-  オブジェクト.メソッド＝クマ.歩く または クマ.食べる  
↑メソッドは、「すること、できること」  

## セル範囲を指定する場合  
- "始点:終点"  
- （例）("B1:D3")  

## if文（条件分岐）  
- 記述方法の例  
```
if Range("A2").Value = "hogehoge商事" Then
	MsgBox "これはhogehoge商事です"
End if
```

| 比較演算子 | 意味 | 例 |
| --- | --- | --- |
| = | 等しい | If Range("A1").Value = "hogehoge商事" Then |
| > | 大なり | If Range("A1").Value > "100" Then |
| >= | 以上 | If Range("A1").Value >= "100" Then |
| < | 小なり | If Range("A1").Value < "100" Then |
| <= | 以下 | If Range("A1").Value <= "100" Then |
| <> | 等しくない | If Range("A1").Value <> "hogehoge商事" Then |

### If ～ Else文、ElseIf文の記述例（Noの場合の処理）

```
例：If文
If 条件式 Then
	真の場合の処理
Else
	偽の場合の処理
End If

例：ElseIf文
If 条件式 Then
	真①の場合の処理
ElseIf
	真②の場合の処理
Else
	偽の場合
End If
```

## 行番号を取得し、変数に記憶させる

```
'r（変数）にB3のセルを代入する
Dim r As Integer
	r = Range("B3").Row
'rの変数にr+1を書き込む
	r = r + 1
'「B列の+r行目」に100を入れる
	Range( "B" & r ).Value = 100
	
サンプル
Sub Seikyunorensyu()

    'r（変数）にJ8のセルの行番号を取得して代入する
    Dim r As Integer
    r = Range("J8").Row     '←.Rowで「行番号」を取得している
    
    If Range("B3").Value = "hogehoge商事" Then

    'B3のセルがhogehoge商事であれば、rの変数にr+1を書き込む
    r = r + 1
    'B3のセルがhogehoge商事であれば、J列r行目～M列r行目に受注データ（C3:F3）の値を入れる
    Range("J" & r & ":" & "M" & r).Value = Range("C3:F3").Value
    End If
   
   '以下のIf文に同じ要領で書いていく
    If Range("B4").Value = "hogehoge商事" Then
        r = r + 1
        Range("J" & r & ":" & "M" & r).Value = Range("C4:F4").Value
    End If
    
    If Range("B5").Value = "hogehoge商事" Then
        r = r + 1
        Range("J" & r & ":" & "M" & r).Value = Range("C5:F5").Value
    End If
        
    If Range("B6").Value = "hogehoge商事" Then
        r = r + 1
        Range("J" & r & ":" & "M" & r).Value = Range("C6:F6").Value
    End If
        
    If Range("B7").Value = "hogehoge商事" Then
        r = r + 1
        Range("J" & r & ":" & "M" & r).Value = Range("C7:F7").Value
    End If
    
End Sub
```