SET ECHO ON
SET FEEDBACK ON
CREATE TABLE nhan_vien (
  id NUMBER PRIMARY KEY,
  ho_ten VARCHAR2(40)
) TABLESPACE ts_g10_data;
INSERT INTO nhan_vien VALUES (1, 'Nguyen Van A');
INSERT INTO nhan_vien VALUES (2, 'Tran Thi B');
COMMIT;
GRANT SELECT ON nhan_vien TO g10_staff;
SELECT id, ho_ten FROM nhan_vien ORDER BY id;
EXIT
