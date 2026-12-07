SET ECHO ON
SET FEEDBACK ON
SET LINESIZE 100
COL name FORMAT A12
COL open_mode FORMAT A12
COL restricted FORMAT A12
COL instance_name FORMAT A8
COL status FORMAT A8
COL logins FORMAT A8
SELECT instance_name, status, logins FROM v$instance;
SELECT name, open_mode, restricted FROM v$pdbs ORDER BY con_id;
ALTER SESSION SET CONTAINER = freepdb1;
SELECT username, account_status FROM dba_users WHERE username = 'QUANLYBAN_ORACLE';
SELECT COUNT(*) app_objects FROM dba_objects WHERE owner = 'QUANLYBAN_ORACLE';
EXIT
