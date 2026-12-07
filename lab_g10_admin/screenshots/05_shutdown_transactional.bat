@echo off
set ORACLE_SID=FREE
title G10_SQLPLUS
mode con: cols=108 lines=44
"C:\app\ducmi\product\26ai\dbhomeFree\bin\sqlplus.exe" -L "/ as sysdba" @C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\sql\05_shutdown_transactional.sql
title G10_SQLPLUS
echo DONE> "C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\screenshots\05_shutdown_transactional.flag"
