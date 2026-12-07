SET ECHO ON
SET FEEDBACK ON
HOST impdp g10_admin/G10lab_2026@//127.0.0.1:1521/g10_lab schemas=G10_OWNER directory=G10_DMP dumpfile=g10_owner.dmp logfile=g10_imp.log
EXIT
