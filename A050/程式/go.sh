#!/bin/bash
# go.sh <dir> <file> <linked file>... : fresh copy of a built book, link caches filled from the recalculated books in <dir>, recalculated
A=${A050_TMP:-/tmp/a050}; Q=$(dirname "$(realpath "$0")"); D=$1; F=$2; shift 2
cp "$A/new/$F" "$D/$F"; L=(); for x in "$@"; do L+=("$D/$x"); done
cat > $A/p/_c.py <<P
import sys; sys.path.insert(0,'$Q')
from cache import write_caches; from vals import vals
a=sys.argv[1]; print('缓存',write_caches(a,{i+1:vals(b) for i,b in enumerate(sys.argv[2:])}))
P
python3 -I $A/p/_c.py "$D/$F" "${L[@]}" && $Q/rl.sh "$D" "$F" keep
