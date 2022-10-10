## ユーザーフォーム作成

1. （VBE上で対象のVBAProjectを選択して）右クリック
2. 挿入
3. ユーザーフォーム

### 補足「Caption」とは？

- フォームに表示される文言

### 入力フォームでよく使われるオブジェクトの種類
#### TextBox：文字入力
#### ComboBox：リスト入力
#### CheckBox：チェックボックス
#### CommandButton：実行ボタン

### Tabキーで順番に移動できる設定

- 「TabIndex」の数値を順番にオブジェクトに振る

## フォームとボタンのオブジェクト名について

- 人間にもプログラムにも分かりやすい名前をつける
> 例：  
> 受注IDのテキストボックス：txtOrdId  
> 受注元のコンボボックス：cmbComp  
> 配送済みのチェックボックス：ChkDeliv  
> 新規追加のボタン：btnAdd  

## 入力モードを決めるIME Modeプロパティ

| 値 | 選択肢 | 説明 |
| --- | --- | --- |
| 0 | fmIMEModeNoControl		 | IME を制御しない (既定値) |
| 1 | fmIMEModeOn				 | IME をオンにする |
| 2 | fmIMEModeOff			 	 | IME をオフ（英語モード） |
| 3 | fmIMEModeDisable		 	 | IME をオフ 　ユーザーはキーボードで IME をオンにできない |
| 4 | fmIMEModeHiragana		 	 | 全角ひらがなモードで IME をオンにする |
| 5 | fmIMEModeKatakana		 	 | 全角カタカナ モードで IME をオンにする |
| 6 | fmIMEModeKatakanaHalf	 	 | 半角カタカナ モードで IME をオンにする |
| 7 | fmIMEModeAlphaFull		 | 全角英数字モードで IME をオンにする |
| 8 | fmIMEModeAlpha			 | 半角英数字モードで IME をオンにする |

**※3と4を使うことが多い**

## 入力文字数を制限するMaxLengthプロパティ

- （フォームを選択した状態で）プロパティを変更する

## フォームの入力データをExcelに転記する処理の例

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
                                
    Range("C" & MAXROW).Value = CmbComp.Value       '受注元
    Range("D" & MAXROW).Value = txtProdId.Value     '商品ID
    Range("E" & MAXROW).Value = txtProdName.Value   '商品名
    Range("F" & MAXROW).Value = txtPrice.Value      '単価
    Range("G" & MAXROW).Value = txtNum.Value        '数量
    Range("H" & MAXROW).Value = txtTotal.Value      '金額
    
    '配送済みチェック
    If ChkDeliv.Value = True Then
        Range("I" & MAXROW).Value = "済み"
    Else
        Range("I" & MAXROW).Value = ""
    End If
    
    '請求済みチェック
    If ChkInv.Value = True Then
        Range("J" & MAXROW).Value = "済み"
    Else
        Range("J" & MAXROW).Value = ""
    End If
    
    '入金済みチェック
    If Chkpay.Value = True Then
        Range("K" & MAXROW).Value = "済み"
    Else
        Range("K" & MAXROW).Value = ""
    End If
    
    '先頭に戻る（受注IDにフォーカスを移動）
    txtOrdId.SetFocus

End Sub
```