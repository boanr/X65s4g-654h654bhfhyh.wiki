<source lang="sql">
select
e.欄位一
e.欄位二
e.欄位三
d.新欄位一
form 表e as e
inner join(
  select 欄位一,count(*) as 新欄位一
  from 表d
  group by 表d的欄位一
) as d
on e.欄位三=d.欄位一

</source>"

等同於
<source lang="sql">
with cte_自己命名 as(
  select 欄位一,count(*) as 新欄位一
  from 表e
  group by 欄位一
)
select
e.欄位一
e.欄位二
e.欄位三
from 表e as e
inner join 表d as d
on e.欄位三=d.欄位一
</source>"