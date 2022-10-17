```
Option Explicit

Private Sub btnAdd_Click()

    Dim MAXROW As Integer
    
    'MATCH関数のために、最終行を取得
    MAXROW = Cells(Rows.Count, 1).End(xlUp).Row
    
    '上書きすべき行番号を取得
    Dim writeRow As Integer
    
    'MATCH関数（ワークシート関数）
    'そのIDは何行目か検索する
    'Match(ID番号, セル範囲, 検索の型（True or "False"）
    writeRow = WorksheetFunction.Match(CInt(txtOrdId.Value), Range("A1:A" & MAXROW), False)
    
    '受注ID
    Range("A" & writeRow).Value = txtOrdId.Value
    
    '日付
    Range("B" & writeRow).Value = txtYear.Value & "/" & _
                                txtMonth.Value & "/" & _
                                txtDay.Value
                                
    Range("C" & writeRow).Value = cmbComp.Value       '受注元
    Range("D" & writeRow).Value = txtProdId.Value     '商品ID
    Range("E" & writeRow).Value = txtProdName.Value   '商品名
    Range("F" & writeRow).Value = txtPrice.Value      '単価
    Range("G" & writeRow).Value = txtNum.Value        '数量
    Range("H" & writeRow).Value = txtTotal.Value      '金額
    
    '配送済みチェック
    If chkDeliv.Value = True Then
        Range("I" & writeRow).Value = "済"
    Else
        Range("I" & writeRow).Value = ""
    End If
    
    '請求済みチェック
    If chkInv.Value = True Then
        Range("J" & writeRow).Value = "済"
    Else
        Range("J" & writeRow).Value = ""
    End If
    
    '入金済みチェック
    If chkPay.Value = True Then
        Range("K" & writeRow).Value = "済"
    Else
        Range("K" & writeRow).Value = ""
    End If
    
    '先頭に戻る（受注IDにフォーカスを移動）
    '今回は更新フォームなので、コメントアウト
    'txtOrdId.SetFocus
    
    '新規追加後に受注IDを更新するために
    '「Call」で初期化処理を呼び出す
    'こちらも今回は更新フォームなので、コメントアウト
    'Call UserForm_Initialize
    
    MsgBox "データ更新完了！！！"
    

End Sub

Private Sub spnOdrId_SpinDown()

txtOrdId.Value = txtOrdId.Value - 1

Call LoadData

End Sub

Private Sub spnOdrId_SpinUp()

txtOrdId.Value = txtOrdId.Value + 1

Call LoadData

End Sub

'データの読み込み
Private Sub LoadData()
    
    '読み込み行番号
    Dim loadRow As Integer
    
    '最終行を取得
    Dim MAXROW As Integer
    MAXROW = Cells(Rows.Count, 1).End(xlUp).Row
    
    'On Error GoToステートメントでラベル名を指定
    On Error GoTo matchError
    
    'MATCH関数（ワークシート関数）
    'そのIDは何行目か検索する
    'Match(ID番号, セル範囲, 検索の型（True or "False"）
    loadRow = WorksheetFunction.Match(CInt(txtOrdId.Value), Range("A1:A" & MAXROW), False)
    
    '更新フォームに最終行のデータの年月日を自動入力
    txtYear.Value = Year(Range("B" & loadRow).Value)
    txtMonth.Value = Month(Range("B" & loadRow).Value)
    txtDay.Value = Day(Range("B" & loadRow).Value)
    
    '受注元
    cmbComp.Value = Range("C" & loadRow).Value
    
    '商品ID
    txtProdId.Value = Range("D" & loadRow).Value
    
    '商品名
    txtProdName.Value = Range("E" & loadRow).Value
    
    '単価
    txtPrice.Value = Range("F" & loadRow).Value
    
    '数量
    txtNum.Value = Range("G" & loadRow).Value
    
    '合計
    txtTotal.Value = Range("H" & loadRow).Value
    
    '配送済みかどうか確認
    If Range("I" & loadRow).Value = "済" Then
        chkDeliv.Value = True
    Else
        chkDeliv.Value = False
    End If
    
    '請求済みかどうか確認
    If Range("J" & loadRow).Value = "済" Then
        chkInv.Value = True
    Else
        chkInv.Value = False
    End If
    
    '入金済みかどうか確認
    If Range("K" & loadRow).Value = "済" Then
        chkPay.Value = True
    Else
        chkPay.Value = False
    End If
    
    Exit Sub
    
matchError:
    
    MsgBox "データがないよ～"
    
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

    'フォームが起動したら入力フォームの受注ID欄に最終行のIDを自動入力
    Dim MAXROW As Integer
    MAXROW = Cells(Rows.Count, 1).End(xlUp).Row
    
    If MAXROW > 4 Then
        txtOrdId = Range("A" & MAXROW).Value
    End If
    
    '更新フォームに最終行のデータの年月日を自動入力
    txtYear.Value = Year(Range("B" & MAXROW).Value)
    txtMonth.Value = Month(Range("B" & MAXROW).Value)
    txtDay.Value = Day(Range("B" & MAXROW).Value)
    
    '受注元
    cmbComp.Value = Range("C" & MAXROW).Value
    
    '商品ID
    txtProdId.Value = Range("D" & MAXROW).Value
    
    '商品名
    txtProdName.Value = Range("E" & MAXROW).Value
    
    '単価
    txtPrice.Value = Range("F" & MAXROW).Value
    
    '数量
    txtNum.Value = Range("G" & MAXROW).Value
    
    '合計
    txtTotal.Value = Range("H" & MAXROW).Value
    
    '配送済みかどうか確認
    If Range("I" & MAXROW).Value = "済" Then
        chkDeliv.Value = True
    Else
        chkDeliv.Value = False
    End If
    
    '請求済みかどうか確認
    If Range("J" & MAXROW).Value = "済" Then
        chkInv.Value = True
    Else
        chkInv.Value = False
    End If
    
    '入金済みかどうか確認
    If Range("K" & MAXROW).Value = "済" Then
        chkPay.Value = True
    Else
        chkPay.Value = False
    End If
    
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