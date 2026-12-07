SET ECHO ON
SET FEEDBACK ON
ALTER SESSION SET CONTAINER = freepdb1;
SELECT username, account_status, default_tablespace
FROM dba_users
WHERE username = 'QUANLYBAN_ORACLE';
SELECT COUNT(*) app_objects FROM dba_objects WHERE owner = 'QUANLYBAN_ORACLE';
EXIT
