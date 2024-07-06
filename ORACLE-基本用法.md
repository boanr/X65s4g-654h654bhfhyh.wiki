SET AUTOTRACE ON '跟蹤sql的計畫與統計資訊
SET linesize 1000
SET timeing on   '跟蹤該語句執行完成的時間

' recursive  calls 走了幾次遞迴
' consistent gets  走了幾次邏輯讀
' physical   reads 走了幾次物理讀

1、create 索引
   create index 索引名 on 表名(列名);
2、drop 索引
   drop index 索引名;
truncate table <table name> '刪除時要補這句，不然是放不出記憶體

where rownum  <=20 '只取前20筆
 