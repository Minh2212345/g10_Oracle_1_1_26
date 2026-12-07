SET PAGESIZE 80 LINESIZE 200 FEEDBACK OFF
SELECT name, open_mode, log_mode FROM v$database;
SELECT name, open_mode, restricted FROM v$pdbs ORDER BY name;
ALTER SESSION SET CONTAINER = FREEPDB1;
SELECT file_name FROM dba_data_files ORDER BY file_id;
SELECT tablespace_name, status FROM dba_tablespaces ORDER BY 1;
SELECT username FROM dba_users WHERE username IN ('QL_THUVIEN','TV_THUTHU','QUANLYBAN_ORACLE');
SELECT COUNT(*) app_tables FROM dba_objects WHERE owner = 'QUANLYBAN_ORACLE';
EXIT
