#!/bin/sh
# 用法: run_gz.sh <她上传档的资料夹> <输出资料夹>   （python -I，程式放在这个资料夹）
d=$(cd "$(dirname "$0")" && pwd); exec python3 -I "$d/build_gz.py" "$@"
