SET PAGESIZE 200 LINESIZE 220 FEEDBACK OFF
ALTER SESSION SET CONTAINER = FREEPDB1;
COLUMN table_name FORMAT A16
COLUMN constraint_name FORMAT A28
COLUMN constraint_type FORMAT A4
COLUMN search_condition FORMAT A70
COLUMN column_name FORMAT A16
COLUMN r_constraint_name FORMAT A28

PROMPT === RANG BUOC ===
SELECT c.table_name, c.constraint_name, c.constraint_type, c.status,
       LISTAGG(cc.column_name, ',') WITHIN GROUP (ORDER BY cc.position) AS columns
FROM   dba_constraints c
LEFT JOIN dba_cons_columns cc
       ON cc.owner = c.owner
      AND cc.constraint_name = c.constraint_name
WHERE  c.owner = 'QL_THUVIEN'
AND    c.constraint_type IN ('P','R','U','C')
GROUP BY c.table_name, c.constraint_name, c.constraint_type, c.status
ORDER BY c.table_name, c.constraint_type, c.constraint_name;

PROMPT === DIEU KIEN CHECK ===
SELECT table_name, constraint_name, search_condition
FROM   dba_constraints
WHERE  owner = 'QL_THUVIEN'
AND    constraint_type = 'C'
AND    search_condition IS NOT NULL
ORDER BY table_name, constraint_name;

PROMPT === KHOA NGOAI ===
SELECT c.table_name, c.constraint_name, rc.table_name AS bang_cha
FROM   dba_constraints c
JOIN   dba_constraints rc
       ON rc.owner = c.r_owner
      AND rc.constraint_name = c.r_constraint_name
WHERE  c.owner = 'QL_THUVIEN'
AND    c.constraint_type = 'R'
ORDER BY c.table_name;

PROMPT === INDEX MOT PHIEU DANG MUON ===
SELECT index_name, uniqueness, status
FROM   dba_indexes
WHERE  owner = 'QL_THUVIEN'
AND    index_name = 'UQ_MOT_PHIEU_DANG_MUON';

SELECT column_expression
FROM   dba_ind_expressions
WHERE  index_owner = 'QL_THUVIEN'
AND    index_name = 'UQ_MOT_PHIEU_DANG_MUON';

PROMPT === TRIGGER ===
SELECT trigger_name, table_name, status
FROM   dba_triggers
WHERE  owner = 'QL_THUVIEN';

EXIT
