## データを集約（group by）
### 構文

> select 列名 from テーブル名 group by 列名;  
> 例：誕生日が1990年代のユーザのみ表示する  
> select last_name, first_name, birthday from users where birthday like '199%' group by last_name, first_name, birthday limit 15;


## データをさらに集約（having）
- havingはテーブルのデータを集約した結果に対して、条件式を適用する場合に使用する\
### 構文

> select 列名 from テーブル名 where 条件式 group by 列名 having 条件式;