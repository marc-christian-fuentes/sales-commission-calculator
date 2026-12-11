#!/bin/bash
# Recalculate an xlsx with LibreOffice (headless) so cached values reflect the formulas.
# usage: tools/recalc.sh in.xlsx outdir
set -e
PROFILE=/tmp/lo-profile
mkdir -p $PROFILE/user
cat > $PROFILE/user/registrymodifications.xcu <<'X'
<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
X
soffice -env:UserInstallation=file://$PROFILE --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$2" "$1" >/dev/null 2>&1
