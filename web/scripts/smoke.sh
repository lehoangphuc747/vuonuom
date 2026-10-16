#!/usr/bin/env bash
# Chạy khi dev server đang chạy. Mọi trang phải trả 200; đường dẫn cũ phải 302.
set -u
BASE=${BASE:-http://localhost:4321}
PAGES=(/ /giao-hang /tim-kiem "/tim-kiem?loai=dat-truoc" /nhan-cong /nhan-cong/cam-vi /nhan-cong/don-vi /khac /bao-cao /vat-tu /ton-kho /khach-hang /khach-hang/1 /cai-dat /hoa-don/1 /hoa-don/1/in /ton-kho.csv)
REDIRECTS=(/giao-hang/moi /dat-truoc /dat-truoc/moi /hoa-don /chi-phi)
fail=0
for p in "${PAGES[@]}"; do
  code=$(curl -s -o /dev/null -w "%{http_code}" "$BASE$p")
  echo "$code $p"
  [ "$code" = "200" ] || fail=1
done
for p in "${REDIRECTS[@]}"; do
  code=$(curl -s -o /dev/null -w "%{http_code}" "$BASE$p")
  echo "$code $p (redirect)"
  [ "$code" = "302" ] || fail=1
done
exit $fail
