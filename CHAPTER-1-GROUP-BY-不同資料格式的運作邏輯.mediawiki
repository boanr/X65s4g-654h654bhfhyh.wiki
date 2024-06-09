示範表格

{| class="wikitable"
|+ 示例数据表
|-
! ID !! PRODUCT !! SALE_COUNT !! DATE !! PRODUCT_TYPE
|-
| 1 || 'APPLE' || 2 || 2024-06-05 || 1
|-
| 2 || 'BANANA' || 3 || 2024-06-04 || 1
|-
| 3 || 'APPLE' || 2 || 2024-06-04 || 1
|-
| 4 || 'BANANA' || 4 || 2024-06-05 || 1
|-
| 5 || 'BANANA' || 2 || 2024-06-07 || 1
|-
| 6 || 'SMART PHONE' || 2 || 2024-06-05 || 2
|}
1. GROUP BY PRODUCT_TYPE (NUMERIC)

<source lang="SQL">
SELECT PRODUCT_TYPE, SUM(SALE_COUNT) AS TOTAL_SALES
FROM your_table_name
GROUP BY PRODUCT_TYPE;
</source>
運作後~~
{| class="wikitable"
|+ 按PRODUCT_TYPE分组的总销售量
|-
! PRODUCT_TYPE !! TOTAL_SALES
|-
| 1 || 13
|-
| 2 || 2
|}
2. GROUP BY PRODUCT (CHAR)
<source lang="SQL">
SELECT PRODUCT, SUM(SALE_COUNT) AS TOTAL_SALES
FROM your_table_name
GROUP BY PRODUCT;
</source>
運作後~~
{| class="wikitable"
|+ 按PRODUCT分组的总销售量
|-
! PRODUCT !! TOTAL_SALES
|-
| 'APPLE' || 4
|-
| 'BANANA' || 9
|-
| 'SMART PHONE' || 2
|}
3. GROUP BY DATE (DATE)
<source lang="SQL">
SELECT DATE, SUM(SALE_COUNT) AS TOTAL_SALES
FROM your_table_name
GROUP BY DATE;
{| class="wikitable"
|+ 按DATE分组的总销售量
|-
! DATE !! TOTAL_SALES
|-
| 2024-06-04 || 5
|-
| 2024-06-05 || 8
|-
| 2024-06-07 || 2
|}

</source>

