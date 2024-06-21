<source lang="sql">
WITH Aggregated AS (
    SELECT 
        STAGE_NAME,
        SUM(QTY) AS TOTAL_QTY
    FROM 
        WIP
    GROUP BY 
        STAGE_NAME
),
Ranked AS (
    SELECT 
        t.OPNO,
        t.STAGE_NAME,
        a.TOTAL_QTY,
        ROW_NUMBER() OVER (PARTITION BY t.STAGE_NAME ORDER BY t.OPNO) AS rn
    FROM 
        WIP t
    JOIN 
        Aggregated a
    ON 
        t.STAGE_NAME = a.STAGE_NAME
)
SELECT 
    OPNO,
    STAGE_NAME,
    TOTAL_QTY
FROM 
    Ranked
WHERE 
    rn = 1
ORDER BY 
    OPNO;

</source>
-----------------------------------

<source lang="sql">
DECLARE
    CURSOR c_aggregated IS
        SELECT STAGE_NAME, SUM(QTY) AS TOTAL_QTY
        FROM your_table
        GROUP BY STAGE_NAME;

    TYPE aggregated_table_type IS TABLE OF c_aggregated%ROWTYPE;
    aggregated_table aggregated_table_type;

    TYPE final_result_type IS RECORD (
        OPNO your_table.OPNO%TYPE,
        STAGE_NAME your_table.STAGE_NAME%TYPE,
        TOTAL_QTY NUMBER
    );

    TYPE final_result_table_type IS TABLE OF final_result_type;
    final_result_table final_result_table_type;

BEGIN
    -- 获取每个 STAGE_NAME 的总和
    OPEN c_aggregated;
    FETCH c_aggregated BULK COLLECT INTO aggregated_table;
    CLOSE c_aggregated;

    -- 获取每个 STAGE_NAME 对应的 OPNO 和总和，并按 OPNO 排序
    FOR i IN 1 .. aggregated_table.COUNT LOOP
        DECLARE
            CURSOR c_opno IS
                SELECT OPNO, STAGE_NAME, TOTAL_QTY
                FROM (
                    SELECT 
                        t.OPNO,
                        t.STAGE_NAME,
                        a.TOTAL_QTY,
                        ROW_NUMBER() OVER (PARTITION BY t.STAGE_NAME ORDER BY t.OPNO) AS rn
                    FROM 
                        your_table t
                    JOIN 
                        (SELECT 
                             STAGE_NAME,
                             SUM(QTY) AS TOTAL_QTY
                         FROM 
                             your_table
                         GROUP BY 
                             STAGE_NAME) a
                    ON 
                        t.STAGE_NAME = a.STAGE_NAME
                )
                WHERE rn = 1
                ORDER BY OPNO;

            temp_result final_result_type;
        BEGIN
            OPEN c_opno;
            FETCH c_opno INTO temp_result;
            CLOSE c_opno;

            final_result_table.EXTEND;
            final_result_table(final_result_table.COUNT) := temp_result;
        END;
    END LOOP;

    -- 输出结果
    FOR i IN 1 .. final_result_table.COUNT LOOP
        DBMS_OUTPUT.PUT_LINE('OPNO: ' || final_result_table(i).OPNO ||
                             ', STAGE_NAME: ' || final_result_table(i).STAGE_NAME ||
                             ', TOTAL_QTY: ' || final_result_table(i).TOTAL_QTY);
    END LOOP;
END;

</source>