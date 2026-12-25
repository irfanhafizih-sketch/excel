#!/bin/bash
# rl.sh <dir> <file> [keep] : recalculate <dir>/<file> (taken from new/ unless "keep") with its links updated
A=${A050_TMP:-/tmp/a050}; Q=$(dirname "$(realpath "$0")"); D=$(realpath "$1"); [ "$3" = keep ] || cp "$A/new/$2" "$D/$2"
P=$(mktemp -d $A/lop_XXXX); mkdir -p $P/user $P/out; rm -f "$D"/.~lock.*
U=$(python3 -c "import urllib.parse,sys;print('file://'+urllib.parse.quote(sys.argv[1]))" "$D")
cat > $P/user/registrymodifications.xcu <<X
<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Calculation"><prop oor:name="UseThreadedCalculationForFormulaGroups" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="UseOpenCL" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="SecureURL" oor:op="fuse"><value><it>$U</it></value></prop></item>
</oor:items>
X
S=$(date +%s.%N)
timeout 400 soffice -env:UserInstallation=file://$P --headless --norestore --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir $P/out "$D/$2" >/dev/null 2>&1
T=$(echo "$(date +%s.%N)-$S"|bc); if [ -s "$P/out/$2" ]; then mv "$P/out/$2" "$D/$2"; echo "$2 重算 $T s"; else echo "$2 失败 $T s"; fi; rm -rf "$P"
