SET PAGESIZE 50 FEEDBACK OFF
SELECT name, open_mode, restricted FROM v$pdbs ORDER BY name;
EXIT
