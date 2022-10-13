## フォームの初期化「UserForm_Initialize()」
### あらかじめ処理したいことを記述

> 例：  
> 受注IDを自動挿入  
> 日付を自動挿入  
> ComboBoxに要素を追加など  

### UserForm_Initializeの追加方法
- VBEで対象のコードが記述されている画面で画面上のリストより選択

## 「Call」で初期化処理を呼び出す

**※初期化処理ではなく登録や追加の処理で呼び出したいので、btnAdd_Click等ののプロシージャに記述する**

```
    '新規追加後に受注IDを更新するために
    '「Call」で初期化処理を呼び出す
    Call UserForm_Initialize
```

## Date関数で今日の日付を取得

- 今日  
> ```Date```
- 年  
> ```Year(Date)```  
- 月  
> ```Month(Date)```  
- 日  
> ```Day(Date)```  

## コンボボックスのリストを追加
### cmbComp.AddItemでワークシートとセルの範囲を指定して追加

### ここまでのサンプル（初期化フォーム含めて）
```
Private Sub btnAdd_Click()

    Dim MAXROW As Integer
    
    '最終行を取得後、その下の行に追記する
    MAXROW = Cells(Rows.Count, 1).End(xlUp).Row + 1
    
    '受注ID
    Range("A" & MAXROW).Value = txtOrdId.Value
    
    '日付
    Range("B" & MAXROW).Value = txtYear.Value & "/" & _
                                txtMonth.Value & "/" & _
                                txtDay.Value
                                
    Range("C" & MAXROW).Value = cmbComp.Value       '受注元
    Range("D" & MAXROW).Value = txtProdId.Value     '商品ID
    Range("E" & MAXROW).Value = txtProdName.Value   '商品名
    Range("F" & MAXROW).Value = txtPrice.Value      '単価
    Range("G" & MAXROW).Value = txtNum.Value        '数量
    Range("H" & MAXROW).Value = txtTotal.Value      '金額
    
    '配送済みチェック
    If chkDeliv.Value = True Then
        Range("I" & MAXROW).Value = "済み"
    Else
        Range("I" & MAXROW).Value = ""
    End If
    
    '請求済みチェック
    If chkInv.Value = True Then
        Range("J" & MAXROW).Value = "済み"
    Else
        Range("J" & MAXROW).Value = ""
    End If
    
    '入金済みチェック
    If chkPay.Value = True Then
        Range("K" & MAXROW).Value = "済み"
    Else
        Range("K" & MAXROW).Value = ""
    End If
    
    '先頭に戻る（受注IDにフォーカスを移動）
    txtOrdId.SetFocus
    
    '新規追加後に受注IDを更新するために
    '「Call」で初期化処理を呼び出す
    Call UserForm_Initialize

End Sub


Private Sub UserForm_Initialize()

    'フォームが起動したら入力フォームの受注ID欄に+1自動挿入
    Dim MAXROW As Integer
    MAXROW = Cells(Rows.Count, 1).End(xlUp).Row
    
    If MAXROW > 4 Then
        txtOrdId = Range("A" & MAXROW).Value + 1
    End If
    
    '入力フォームに今日の年月日を自動入力
    txtYear.Value = Year(Date)
    txtMonth.Value = Month(Date)
    txtDay.Value = Day(Date)
    
    '会社名リストの最終行を取得
    Dim cMAXROW As Integer
    cMAXROW = Worksheets("リスト").Cells(Rows.Count, 1).End(xlUp).Row
    
    'コンボボックスに会社名リストを追加
    Dim i As Integer
    For i = 3 To cMAXROW
        cmbComp.AddItem Worksheets("リスト").Range("A" & i).Value
    Next
    
End Sub
```