SET ECHO ON
SET FEEDBACK ON
SET LINESIZE 100
SET PAGESIZE 30
COL instance_name FORMAT A8
COL status FORMAT A8
COL database_status FORMAT A10
COL logins FORMAT A8
SELECT instance_name, status, database_status, logins FROM v$instance;
COL name FORMAT A10
COL open_mode FORMAT A12
COL log_mode FORMAT A12
SELECT name, open_mode, log_mode, cdb FROM v$database;
COL name FORMAT A12
COL restricted FORMAT A12
SELECT con_id, name, open_mode, restricted FROM v$pdbs ORDER BY con_id;
COL username FORMAT A20
SELECT con_id, username, status FROM v$session WHERE username IS NOT NULL ORDER BY 1, 2;
EXIT
