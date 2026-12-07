SET ECHO ON
SET FEEDBACK ON
ALTER SESSION SET CONTAINER = g10_lab;
REVOKE CREATE VIEW FROM g10_app_role;
SELECT privilege FROM dba_sys_privs WHERE grantee = 'G10_APP_ROLE' ORDER BY 1;
SELECT owner, table_name, privilege, grantee
FROM dba_tab_privs
WHERE grantee = 'G10_STAFF';
EXIT
