SET ECHO ON
SET FEEDBACK ON
SET LINESIZE 100
ALTER SESSION SET CONTAINER = g10_lab;
HOST copy /Y C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\backup\ts_g10_rec01.dbf C:\APP\DUCMI\PRODUCT\26AI\ORADATA\FREE\G10_LAB\ts_g10_rec01.dbf
ALTER TABLESPACE ts_g10_rec ONLINE;
SELECT id, note FROM g10_rec_tab;
EXIT
