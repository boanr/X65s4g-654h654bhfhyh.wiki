SET AUTOTRACE ON '跟蹤sql的計畫與統計資訊
SET linesize 1000
SET timeing on   '跟蹤該語句執行完成的時間

' recursive  calls 走了幾次遞迴
' consistent gets  走了幾次邏輯讀
' physical   reads 走了幾次物理讀

* 建立索引
<source lang="SQL">
   create index 索引名 on 表名(列名);
</source>
* 查詢索引
<source lang="SQL">
   SELECT CONSTRAINT_NAME FROM DBA_CONSTRAINTS WHERE TABLE_NAME='TAB_TEST';
</source>


* 添加主鍵約束
<source lang="SQL">
  ALTER TABLE TAB_TEST
  ADD CONSTRAINT PK_TAB_TEST
  PRIMARY KEY
  (JOB_ORDER_NO, DIMM_ID, MRP_GROUP_CD, ITEM_CAT);
</source>
* 查詢主鍵約束
<source lang="SQL">
  SELECT CONSTRAINT_NAME FROM DBA_CONSTRAINTS WHERE TABLE_NAME='TAB_TEST';
</source>

* 刪除對應的約束就會自動刪除該索引
<source lang="SQL">
   ALTER TABLE TAB_TEST DROP CONSTRAINT PK_TAB_TEST;
</source>

truncate table <table name> '刪除時要補這句，不然是放不出記憶體

where rownum  <=20 '只取前20筆
 