-- ID sequences for RT_MC_DATA_RECORD and RT_MC_DEPARTMENT_SIGNOFF.
-- They replace "highest ID + 1", which could give two users the same ID.
-- Run once while the application is stopped, BEFORE deploying the version that uses them.

DECLARE
    v_start NUMBER;
BEGIN
    SELECT NVL(FLOOR(MAX(ID)), 0) + 1 INTO v_start FROM RT_MC_DATA_RECORD;
    EXECUTE IMMEDIATE 'CREATE SEQUENCE RT_MC_DATA_RECORD_SEQ START WITH ' || v_start
        || ' INCREMENT BY 1 NOCACHE NOCYCLE ORDER';

    SELECT NVL(FLOOR(MAX(ID)), 0) + 1 INTO v_start FROM RT_MC_DEPARTMENT_SIGNOFF;
    EXECUTE IMMEDIATE 'CREATE SEQUENCE RT_MC_DEPT_SIGNOFF_SEQ START WITH ' || v_start
        || ' INCREMENT BY 1 NOCACHE NOCYCLE ORDER';
END;
/

-- Check 1: a cell must have only one record per period. This must list a primary key / unique constraint on
-- FORM_MODE, REPORT_DATE, CELL_NAME, TIMEPERIOD; without it two first-time saves of the SAME cell create two records.
SELECT c.CONSTRAINT_NAME, c.CONSTRAINT_TYPE, cc.COLUMN_NAME
  FROM USER_CONSTRAINTS c
  JOIN USER_CONS_COLUMNS cc ON cc.CONSTRAINT_NAME = c.CONSTRAINT_NAME
 WHERE c.TABLE_NAME = 'RT_MC_DATA_RECORD' AND c.CONSTRAINT_TYPE IN ('P', 'U')
 ORDER BY c.CONSTRAINT_NAME, cc.POSITION;

-- Check 2: IDs that were already given out twice (should return no rows).
SELECT ID, COUNT(*) FROM RT_MC_DATA_RECORD GROUP BY ID HAVING COUNT(*) > 1;
