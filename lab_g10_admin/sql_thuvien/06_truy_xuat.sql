SET PAGESIZE 80 LINESIZE 200 FEEDBACK ON
CONNECT QL_THUVIEN/"ThuVien#2026"@localhost:1521/FREEPDB1

PROMPT === 1 ===
SELECT s.ma_sach, s.ten_sach, t.ten_the_loai, n.ten_nxb, g.ho_ten AS tac_gia
FROM   sach s
JOIN   the_loai t ON t.ma_the_loai = s.ma_the_loai
JOIN   nha_xuat_ban n ON n.ma_nxb = s.ma_nxb
JOIN   tac_gia g ON g.ma_tac_gia = s.ma_tac_gia
ORDER BY s.ma_sach;

PROMPT === 2 ===
SELECT b.ma_ban_sao, s.ten_sach, b.tinh_trang
FROM   ban_sao b
JOIN   sach s ON s.ma_sach = b.ma_sach
WHERE  b.trang_thai = 'SAN_SANG'
ORDER BY s.ten_sach, b.ma_ban_sao;

PROMPT === 3 ===
SELECT p.ma_phieu, d.ho_ten AS doc_gia, s.ten_sach, p.ngay_muon, p.ngay_hen_tra
FROM   phieu_muon p
JOIN   doc_gia d ON d.ma_doc_gia = p.ma_doc_gia
JOIN   ban_sao b ON b.ma_ban_sao = p.ma_ban_sao
JOIN   sach s ON s.ma_sach = b.ma_sach
WHERE  p.trang_thai = 'DANG_MUON'
ORDER BY p.ngay_hen_tra;

PROMPT === 4 ===
SELECT ma_phieu, ho_ten, ten_sach, ngay_hen_tra, so_ngay, phat_du_kien
FROM   v_qua_han
ORDER BY so_ngay DESC;

PROMPT === 5 ===
SELECT d.ma_doc_gia, d.ho_ten, d.ngay_het_han
FROM   doc_gia d
WHERE  d.trang_thai = 'CON_HAN'
AND    d.ngay_het_han >= TRUNC(SYSDATE)
ORDER BY d.ho_ten;

PROMPT === 6 ===
SELECT t.ten_the_loai, COUNT(p.ma_phieu) AS luot_muon
FROM   the_loai t
LEFT JOIN sach s ON s.ma_the_loai = t.ma_the_loai
LEFT JOIN ban_sao b ON b.ma_sach = s.ma_sach
LEFT JOIN phieu_muon p ON p.ma_ban_sao = b.ma_ban_sao
GROUP BY t.ten_the_loai
ORDER BY luot_muon DESC, t.ten_the_loai;

PROMPT === 7 ===
SELECT s.ten_sach, b.ma_ban_sao, b.trang_thai, b.tinh_trang
FROM   sach s
JOIN   ban_sao b ON b.ma_sach = s.ma_sach
ORDER BY s.ten_sach, b.ma_ban_sao;

PROMPT === 8 ===
SELECT p.ma_phieu, d.ho_ten, s.ten_sach, p.ngay_tra, p.tien_phat
FROM   phieu_muon p
JOIN   doc_gia d ON d.ma_doc_gia = p.ma_doc_gia
JOIN   ban_sao b ON b.ma_ban_sao = p.ma_ban_sao
JOIN   sach s ON s.ma_sach = b.ma_sach
WHERE  p.trang_thai = 'DA_TRA'
AND    p.tien_phat > 0
ORDER BY p.tien_phat DESC;

PROMPT === 9 ===
SELECT s.ma_sach, s.ten_sach
FROM   sach s
WHERE  NOT EXISTS (
         SELECT 1
         FROM   ban_sao b
         JOIN   phieu_muon p ON p.ma_ban_sao = b.ma_ban_sao
         WHERE  b.ma_sach = s.ma_sach
       );

PROMPT === 10 ===
SELECT n.ho_ten AS thu_thu, COUNT(*) AS so_phieu
FROM   nhan_vien n
JOIN   phieu_muon p ON p.ma_nv = n.ma_nv
GROUP BY n.ho_ten
ORDER BY so_phieu DESC;

EXIT
