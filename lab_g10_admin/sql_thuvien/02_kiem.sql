SET PAGESIZE 100 LINESIZE 200 FEEDBACK ON
ALTER SESSION SET CONTAINER = FREEPDB1;
SELECT ma_tac_gia, ho_ten, nam_sinh FROM ql_thuvien.tac_gia ORDER BY 1;
SELECT ma_sach, ten_sach FROM ql_thuvien.sach ORDER BY 1;
SELECT ma_ban_sao, ma_sach, trang_thai FROM ql_thuvien.ban_sao ORDER BY 1;
SELECT ma_phieu, ma_ban_sao, trang_thai, tien_phat FROM ql_thuvien.phieu_muon ORDER BY 1;
SELECT ten_the_loai FROM ql_thuvien.the_loai ORDER BY 1;
SELECT COUNT(*) app_tables FROM dba_objects WHERE owner = 'QUANLYBAN_ORACLE';
EXIT
