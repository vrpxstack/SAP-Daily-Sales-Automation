-- Example SAP Business One HANA sales report template.
-- Copy to sql/Daily_Report_Template.sql (gitignored) and adjust the schema,
-- debit-note series names, and custom UDF column names for your SAP tenant.
-- Required placeholders: two FROM-date tokens and two TO-date tokens.

SET SCHEMA "YOUR_SCHEMA";

SELECT DISTINCT
    CASE
        WHEN a0."SeriesName" IN ('DN1/23', 'DN2/23', 'DN3/23', 'DN4/23') THEN 'A/R DEBIT NOTE'
        ELSE 'A/R Invoice'
    END AS "Document Type",
    T0."CardCode" AS "Party Code",
    T0."CardName" AS "Party Name",
    T12."BPLName" AS "Branch",
    T0."NumAtCard" AS "PARTY ORDER NO",
    a3."SeriesName" || '/' || t7."DocNum" AS "SO No",
    t7."DocDate" AS "SO Date",
    a2."SeriesName" || '/' || t5."DocNum" AS "PI NO",
    t5."DocDate" AS "PI Date",
    a1."SeriesName" || '/' || T3."DocNum" AS "DelNo",
    T3."DocDate" AS "DelDate",
    a0."SeriesName" || '/' || t0."DocNum" AS "Invoice No",
    t0."DocDate" AS "Invoice Date",
    MONTH(T0."DocDate") || YEAR(T0."DocDate") AS "Invoice Month",
    T1."ItemCode" AS "Code",
    T8."ItmsGrpCod" AS "Family",
    t10."ChapterID" AS "HSNcode",
    T1."LineNum" + 1 AS "Line Num",
    '' AS "Serial/Batch No.",
    t1."Quantity" AS "Quantity",
    t1."unitMsr" AS "UOM",
    t1."LineTotal" AS "Amount",
    IFNULL((SELECT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN SUM(x."TaxSum") ELSE 0 END)
            FROM INV4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -100
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1), 0) AS "CGSTAmt",
    IFNULL((SELECT DISTINCT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN x."TaxRate" ELSE 0 END)
            FROM INV4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -100
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1 GROUP BY x."TaxRate"), 0) AS "CGSTRate",
    IFNULL((SELECT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN SUM(x."TaxSum") ELSE 0 END)
            FROM INV4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" IN (-110, -150)
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1), 0) AS "SGSTAmt",
    IFNULL((SELECT DISTINCT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN x."TaxRate" ELSE 0 END)
            FROM INV4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" IN (-110, -150)
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1 GROUP BY x."TaxRate"), 0) AS "SGSTRate",
    IFNULL((SELECT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN SUM(x."TaxSum") ELSE 0 END)
            FROM INV4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -120
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1), 0) AS "IGSTAmt",
    IFNULL((SELECT DISTINCT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN x."TaxRate" ELSE 0 END)
            FROM INV4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -120
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1 GROUP BY x."TaxRate"), 0) AS "IGSTRate",
    t1."LineTotal" AS "Total Amount",
    T8."ItmsGrpCod" AS "Division",
    '' AS "AR Credit Memo No & dt",
    T1."ObjType" AS "SAP ObjType",
    T1."DocEntry" AS "SAP DocEntry",
    T1."LineNum" AS "SAP LineNum"
FROM OINV t0
INNER JOIN INV1 t1 ON t1."DocEntry" = t0."DocEntry"
LEFT OUTER JOIN NNM1 a0 ON a0."Series" = t0."Series"
LEFT OUTER JOIN DLN1 t2 ON t2."DocEntry" = t1."BaseEntry" AND t2."LineNum" = t1."BaseLine" AND t2."ObjType" = t1."BaseType"
LEFT OUTER JOIN ODLN t3 ON t3."DocEntry" = t2."DocEntry"
LEFT OUTER JOIN NNM1 a1 ON a1."Series" = t3."Series"
LEFT OUTER JOIN RDR1 t4 ON t4."DocEntry" = t2."BaseEntry" AND t4."LineNum" = t2."BaseLine" AND t4."ObjType" = t2."BaseType"
LEFT OUTER JOIN ORDR t5 ON t5."DocEntry" = t4."DocEntry"
LEFT OUTER JOIN NNM1 a2 ON a2."Series" = t5."Series"
LEFT OUTER JOIN QUT1 t6 ON t6."DocEntry" = t4."BaseEntry" AND t6."LineNum" = t4."BaseLine" AND t6."ObjType" = t4."BaseType"
LEFT OUTER JOIN OQUT t7 ON t7."DocEntry" = t6."DocEntry"
LEFT OUTER JOIN NNM1 a3 ON a3."Series" = t7."Series"
LEFT OUTER JOIN OITM T8 ON T8."ItemCode" = T1."ItemCode"
LEFT OUTER JOIN OCHP t10 ON t10."AbsEntry" = t1."HsnEntry"
LEFT OUTER JOIN OBPL t12 ON t12."BPLId" = t0."BPLId"
WHERE T0."DocDate" >= TO_DATE('@@FROM_DATE@@', 'YYYY-MM-DD')
  AND T0."DocDate" <= TO_DATE('@@TO_DATE@@', 'YYYY-MM-DD')
  AND T0."CANCELED" = 'N'

UNION ALL

SELECT DISTINCT
    'A/R Credit Memo' AS "Document Type",
    T0."CardCode" AS "Party Code",
    T0."CardName" AS "Party Name",
    T12."BPLName" AS "Branch",
    T0."NumAtCard" AS "PARTY ORDER NO",
    a3."SeriesName" || '/' || t7."DocNum" AS "SO No",
    t7."DocDate" AS "SO Date",
    a2."SeriesName" || '/' || t5."DocNum" AS "PI NO",
    t5."DocDate" AS "PI Date",
    a1."SeriesName" || '/' || T3."DocNum" AS "DelNo",
    T3."DocDate" AS "DelDate",
    a0."SeriesName" || '/' || t0."DocNum" AS "Invoice No",
    t0."DocDate" AS "Invoice Date",
    MONTH(T0."DocDate") || YEAR(T0."DocDate") AS "Invoice Month",
    T1."ItemCode" AS "Code",
    T8."ItmsGrpCod" AS "Family",
    t10."ChapterID" AS "HSNcode",
    T1."LineNum" + 1 AS "Line Num",
    '' AS "Serial/Batch No.",
    -1 * t1."Quantity" AS "Quantity",
    t1."unitMsr" AS "UOM",
    -1 * t1."LineTotal" AS "Amount",
    -1 * IFNULL((SELECT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN SUM(x."TaxSum") ELSE 0 END)
                 FROM RIN4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -100
                   AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1), 0) AS "CGSTAmt",
    IFNULL((SELECT DISTINCT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN x."TaxRate" ELSE 0 END)
            FROM RIN4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -100
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1 GROUP BY x."TaxRate"), 0) AS "CGSTRate",
    -1 * IFNULL((SELECT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN SUM(x."TaxSum") ELSE 0 END)
                 FROM RIN4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" IN (-110, -150)
                   AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1), 0) AS "SGSTAmt",
    IFNULL((SELECT DISTINCT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN x."TaxRate" ELSE 0 END)
            FROM RIN4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" IN (-110, -150)
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1 GROUP BY x."TaxRate"), 0) AS "SGSTRate",
    -1 * IFNULL((SELECT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN SUM(x."TaxSum") ELSE 0 END)
                 FROM RIN4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -120
                   AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1), 0) AS "IGSTAmt",
    IFNULL((SELECT DISTINCT (CASE WHEN SUM(x."RvsChrgTax") <= 0 THEN x."TaxRate" ELSE 0 END)
            FROM RIN4 x WHERE x."DocEntry" = t0."DocEntry" AND x."staType" = -120
              AND x."LineNum" = t1."LineNum" AND x."RelateType" = 1 GROUP BY x."TaxRate"), 0) AS "IGSTRate",
    -1 * t1."LineTotal" AS "Total Amount",
    T8."ItmsGrpCod" AS "Division",
    '0' AS "AR Credit Memo No & dt",
    T1."ObjType" AS "SAP ObjType",
    T1."DocEntry" AS "SAP DocEntry",
    T1."LineNum" AS "SAP LineNum"
FROM ORIN t0
INNER JOIN RIN1 t1 ON t1."DocEntry" = t0."DocEntry"
LEFT OUTER JOIN NNM1 a0 ON a0."Series" = t0."Series"
LEFT OUTER JOIN INV1 t_1 ON t_1."DocEntry" = t1."BaseEntry" AND t_1."LineNum" = t1."BaseLine" AND t_1."ObjType" = t1."BaseType"
LEFT OUTER JOIN DLN1 t2 ON t2."DocEntry" = t_1."BaseEntry" AND t2."LineNum" = t_1."BaseLine" AND t2."ObjType" = t_1."BaseType"
LEFT OUTER JOIN ODLN t3 ON t3."DocEntry" = t2."DocEntry"
LEFT OUTER JOIN NNM1 a1 ON a1."Series" = t3."Series"
LEFT OUTER JOIN RDR1 t4 ON t4."DocEntry" = t2."BaseEntry" AND t4."LineNum" = t2."BaseLine" AND t4."ObjType" = t2."BaseType"
LEFT OUTER JOIN ORDR t5 ON t5."DocEntry" = t4."DocEntry"
LEFT OUTER JOIN NNM1 a2 ON a2."Series" = t5."Series"
LEFT OUTER JOIN QUT1 t6 ON t6."DocEntry" = t4."BaseEntry" AND t6."LineNum" = t4."BaseLine" AND t6."ObjType" = t4."BaseType"
LEFT OUTER JOIN OQUT t7 ON t7."DocEntry" = t6."DocEntry"
LEFT OUTER JOIN NNM1 a3 ON a3."Series" = t7."Series"
LEFT OUTER JOIN OITM T8 ON T8."ItemCode" = T1."ItemCode"
LEFT OUTER JOIN OCHP t10 ON t10."AbsEntry" = t1."HsnEntry"
LEFT OUTER JOIN OBPL t12 ON t12."BPLId" = t0."BPLId"
WHERE T0."DocDate" >= TO_DATE('@@FROM_DATE@@', 'YYYY-MM-DD')
  AND T0."DocDate" <= TO_DATE('@@TO_DATE@@', 'YYYY-MM-DD')
  AND T0."CANCELED" = 'N';
