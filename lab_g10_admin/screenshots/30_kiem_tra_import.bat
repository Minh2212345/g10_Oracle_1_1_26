@echo off
set ORACLE_SID=FREE
title G10_SQLPLUS
mode con: cols=108 lines=44
"C:\app\ducmi\product\26ai\dbhomeFree\bin\sqlplus.exe" -L "g10_owner/G10lab_2026@//127.0.0.1:1521/g10_lab" @C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\sql\30_kiem_tra_import.sql
title G10_SQLPLUS
echo DONE> "C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\screenshots\30_kiem_tra_import.flag"
