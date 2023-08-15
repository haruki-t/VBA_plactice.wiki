## 記述順序

1. select 取得する列の指定
1. from テーブルの指定
1. where 絞り込みの指定
1. group by グループ条件の指定
1. having グループ化後の絞り込み条件の指定
1. order by 並び替え条件の指定
1. limit 取得する行数の指定

## 記述の雛形

> select 列名 from テーブル名 where 絞り込みの指定 group by グループ条件の指定 having グループ化後の絞り込み条件の指定 order by 並び替え条件 limit 行数指定;