SET ECHO ON
SET FEEDBACK ON
SET LINESIZE 100
SET PAGESIZE 30
ALTER SESSION SET CONTAINER = g10_lab;
ALTER DATABASE DATAFILE 'C:\APP\DUCMI\PRODUCT\26AI\ORADATA\FREE\G10_LAB\ts_g10_demo01.dbf'
  AUTOEXTEND OFF;
ALTER TABLESPACE ts_g10_demo RENAME TO ts_g10_work;
COL tablespace_name FORMAT A14
COL status FORMAT A9
COL contents FORMAT A10
COL bigfile FORMAT A7
SELECT tablespace_name, status, contents, bigfile
FROM dba_tablespaces
WHERE tablespace_name LIKE 'TS_G10%'
ORDER BY 1;
COL autoextensible FORMAT A4
SELECT tablespace_name, ROUND(bytes/1024/1024,1) mb, autoextensible, file_id
FROM dba_data_files
WHERE tablespace_name LIKE 'TS_G10%'
ORDER BY file_id;
COL mb FORMAT 9990.0
SELECT tablespace_name, COUNT(*) extents, ROUND(SUM(bytes)/1024/1024,1) free_mb
FROM dba_free_space
WHERE tablespace_name LIKE 'TS_G10%'
GROUP BY tablespace_name
ORDER BY 1;
EXIT
