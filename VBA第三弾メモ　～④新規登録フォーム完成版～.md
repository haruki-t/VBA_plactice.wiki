```
Option Explicit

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

Private Sub spnProdId_SpinUp()

    'もし数値じゃなければ0を代入
    If IsNumeric(txtProdId.Value) = False Then
    
        txtProdId.Value = 0
        
    End If
          
    txtProdId.Value = txtProdId.Value + 1

End Sub

Private Sub spnProdId_SpinDown()

    'もし数値じゃなければ0を代入
    If IsNumeric(txtProdId.Value) = False Then
    
        txtProdId.Value = 0
        
    End If
          
    txtProdId.Value = txtProdId.Value - 1

End Sub

Private Sub spnNum_SpinUp()

    'もし数値じゃなければ0を代入
    If IsNumeric(txtNum.Value) = False Then
    
        txtNum.Value = 0
        
    End If
          
    txtNum.Value = txtNum.Value + 1

End Sub

Private Sub spnNum_SpinDown()

    'もし数値じゃなければ0を代入
    If IsNumeric(txtNum.Value) = False Then
    
        txtNum.Value = 0
        
    End If
          
    txtNum.Value = txtNum.Value - 1

End Sub

Private Sub txtNum_Change()

    '同じ処理は関数で呼び出す
    Call CalcTotal

End Sub

Private Sub txtPrice_Change()

    '同じ処理は関数で呼び出す
    Call CalcTotal
    
End Sub

Private Sub CalcTotal()

    '数値か確認（空白や文字列でないか）
    If IsNumeric(txtPrice.Value) = True _
    And IsNumeric(txtNum.Value) = True Then

        '合計金額を計算
        txtTotal.Value = txtPrice.Value * txtNum.Value

    Else
    
        txtTotal.Value = ""
        
    End If
    
End Sub

Private Sub txtProdId_Change()

    '最終行を取得
    Dim MAXROW As Integer
    MAXROW = Worksheets("リスト").Cells(Rows.Count, 5).End(xlUp).Row

    '商品IDが入力・変更されたら商品名を「リスト」から判定して入力をする
    'On Error GoToステートメントを利用して、エラーになったら商品名を空白にする
    On Error GoTo vlookError
    
    txtProdName.Value = _
        WorksheetFunction.VLookup(CInt(txtProdId.Value), Worksheets("リスト").Range("C3:E" & MAXROW), 2, False)
        
    
    '商品IDが入力・変更されたら単価を「リスト」から判定して入力をする
    txtPrice.Value = _
        WorksheetFunction.VLookup(CInt(txtProdId.Value), Worksheets("リスト").Range("C3:E" & MAXROW), 3, False)
        
    Exit Sub
    
vlookError:
    
    txtProdName.Value = ""
    txtPrice.Value = ""
    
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