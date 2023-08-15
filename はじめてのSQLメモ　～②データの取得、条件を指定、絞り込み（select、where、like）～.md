## データの取得（select文） 
### 構文  
> select 列1,列2・・・ from テーブル名;  
> 全ての列を取り出したい場合は、  
> select * from テーブル名;  
> 例：ユーザ一覧情報を取り出す  
> select * from users;  

## コメントアウト
### 行ごとコメントアウト（--）  
> 例：  
> -- select * from users;  

### 範囲を指定してコメントアウト（/* */）  
- 複数行にわたってコメントアウトする際等に使用  
> 例：  
> /* select * from users; */
> /* select * from users;  
> select * from products; */  

## 列に別名をつける（as）  
> 例：商品名と価格の値を取り出す時に表示を変える（カラム名を変えている訳ではない）  
> select name as 商品名, price as 価格 from products;  

## 列の値に対して演算を行う
- テーブルから抽出した結果をそのまま使うだけでなく、計算した結果を出力することができる  
> 例：
> select  
> name as 商品名,  
> price as 価格,  
> price * 1.1 as 税込価格  
> from  
> products;  

## 条件を指定してデータを取得（where）
### 構文  
> select 列1,列2・・・ from テーブル名 where 条件;  
> 例：商品価格が9800円以上の商品の商品情報を取得
> select name, price from products where price >= 9800;  

## パターンマッチングによる絞り込み（like）  
### ワイルドカードについて  
1. '%'・・・0文字以上の任意の文字列  
2. '_'・・・任意の1文字  

> 例：「中」から始まる苗字のユーザ一覧の取得  
> select * from users where last_name like '中%';

> 例：「子」で終わる3文字の名前のユーザ一覧の取得  
> select * from users  where first_name like '__子';

## 取得件数を制限する（limit）
### 構文  
> select 列1,列2・・・ from テーブル名 limit （取得を開始したい場所、つまりオフセット） 取得したい件数;  
> 例：商品一覧から10件取得  
> select * from products limit 10: