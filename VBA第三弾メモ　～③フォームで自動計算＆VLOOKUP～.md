## Changeイベント
### change（変更）を受けたら計算を実行する

**※ユーザーが何らかの操作を実行することを「イベント」と呼ぶ**  
btnAdd_Clickプロシージャの「click」もイベント  

## 数値か確認する【IsNumeric関数】

- 空白や文字列の場合、計算をせずに空白を代入する  

## 自動計算（changeイベント）サンプル

```
Private Sub txtNum_Change()

    '数値か確認（空白や文字列でないか）
    If IsNumeric(txtPrice.Value) = True _
    And IsNumeric(txtNum.Value) = True Then

        '合計金額を計算
        txtTotal.Value = txtPrice.Value * txtNum.Value

    Else
    
        txtTotal.Value = ""
        
    End If

End Sub
```

## 代表的なコントロールのイベント

| イベント名 | 操作 |
| --- | --- |
| Activate | オブジェクトがアクティブ（有効になった） |
| Change | 値や項目が変更された |
| Click | クリックされた |
| KeyDown | キーを押された |
| KeyUp | キーを離した |
| KeyPress | 文字キーを押された |
| SpinDown | 下向きや左向き矢印のスピンボタンを押された |
| SpinUp | 上向きや右向き矢印のスピンボタンを押された |

## IDを入力したら商品名・単価も入力【VLOOKUP関数】
### VBAでワークシート関数（SUM・VLOOKUP等）を使う場合はWorksheetFunctionを使用する

> 式：  
> WorksheetFunction.VLookup(検索値, 検索範囲, 列番号, True or False)  
> ※Trueは近似一致、Falseは完全一致
> 例：  
> '商品IDのテキストボックスからは文字列データとして参照されてしまうため  
> 'CInt関数で数値型に変換する  
> WorksheetFunction.VLookup(CInt(txtProdId.Value), Worksheets("リスト").Range("C3:E12"), 2, False)    

## On Error GoToステートメント（エラー対策）
### 次の処理の途中でエラーになったら、ラベルに行ってね
#### On Error GoToステートメント記述方法  

> On Error GoTo ＜ラベル名＞  
> ---（何らかの）処理---  
> Exit Sub  
> ＜ラベル名＞:  
> ---エラーの際の処理---  

## On Error GoToステートメントサンプル

```
Private Sub txtProdId_Change()

    '商品IDが入力・変更されたら以下の処理を行う
    'On Error GoToステートメントを利用して、エラーになったら商品名を空白にする
    On Error GoTo VLOOKUPERROR
    
    txtProdName.Value = _
        WorksheetFunction.VLookup(CInt(txtProdId.Value), Worksheets("リスト").Range("C3:E12"), 2, False)
        
    Exit Sub
    
VLOOKUPERROR:
    
    txtProdName.Value = ""

End Sub
```

## ここまでのサンプル

```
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
```

## スピンボタン
### クリックやキーボードの上下で商品IDや数量を増減できる

### SpinUp・SpinDown記述サンプル

```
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
```