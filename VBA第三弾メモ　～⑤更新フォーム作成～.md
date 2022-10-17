## フォームを複製するには？

1. 新規Excelブックを作成
2. （VBEにて）新規ブックにUserForm1を複製
3. フォームのオブジェクト名を「UserForm2」に変更
4. 「UserForm2」をもとのプロジェクトに複製
5. 一つのプロジェクト内にUserForm1と2ができる

## 手順①【プロパティの変更】見た目の動作を中心に変更していく

- （全体の）Captionを変更  
- スピンボタン「spnOdrId」を追加  
- Enableプロパティを「False」に変更（操作不能にする）  
- （更新ボタンの）Captionを変更する  

## 手順②【初期化（Initialize）処理を変更】

- 新規登録フォームの初期化  
> 最終ID＋１を新規追加フォームに自動入力  
> 本日の日付を新規追加フォームに自動入力  

- 更新フォームの初期化  
> 最終データを全て読み込んで更新フォームに自動入力  

## 手順③【更新ボタンの作成】

1. 「新規追加」ボタンをコピー⇒複製
1. 「マクロの登録」⇒「編集」
1. 新規プロシージャ作成（更新ボタン_Click()など）
1. UserForm1.ShowからUserForm2.Showに書き換える

## 手順④【受注IDのスピンボタンを押すたびにIDを変えて、IDにあうデータを読み込む】
### ④-1.準備として、受注IDをスピンボタンで変更できるようにしておく

```
Private Sub spnOdrId_SpinDown()

txtOrdId.Value = txtOrdId.Value - 1

Call LoadData

End Sub

Private Sub spnOdrId_SpinUp()

txtOrdId.Value = txtOrdId.Value + 1

Call LoadData

End Sub
```

### ④-2.MATCH関数で受注IDと一致する行番号を取得する
#### MATCH関数（ワークシート関数）

- 指定したIDが何行目か検索する  

> 記述方法：
> Match(ID番号, セル範囲, 検索の型（True or "False"）

```
サンプル
loadRow = WorksheetFunction.Match(CInt(txtOrdId.Value), Range("A1:A100"), False)
```

### ④-3.一致した受注IDのデータをシートから更新フォームに自動入力する
#### 初期化フォームから一部コピーして変更する

```
'データの読み込み
Private Sub LoadData()
    
    '読み込み行番号
    Dim loadRow As Integer
    
    '最終行を取得
    Dim MAXROW As Integer
    MAXROW = Cells(Rows.Count, 1).End(xlUp).Row
    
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

End Sub
```

## 手順⑤【スピンボタンのエラー対策（On Error GoToステートメント）】存在しない受注IDが入力された時

```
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
```

## 手順⑥【「更新ボタン」を押したら、データを更新する】

```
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
```