#!/usr/bin/env bash
# Chạy khi `npx astro dev --port 4321` đang chạy. Mọi trang phải trả 200.
set -u
BASE=${BASE:-http://localhost:4321}
PAGES=(/ /cai-dat /khach-hang /giao-hang/moi /dat-truoc/moi /hoa-don /dat-truoc /hoa-don/1 /khach-hang/1 /hoa-don/1/in /ton-kho /ton-kho.csv /chi-phi "/chi-phi?loai=labor" /ba-me /bao-cao)
fail=0
for p in "${PAGES[@]}"; do
  code=$(curl -s -o /dev/null -w "%{http_code}" "$BASE$p")
  echo "$code $p"
  [ "$code" = "200" ] || fail=1
done
exit $fail
