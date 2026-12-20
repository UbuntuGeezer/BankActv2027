#!/bin/bash
# GetBasList.sh - Get .bas block list from BankActivity .bas Module.
#	1/3/26.	wmk.
#
# Usage. bash  GetBasList.sh <xbamodule>
#
#	<xbamodule> = .xba module name (e.g. Module1)
#
# Entry. Basic/<xbamodule>/<xbamodule>.xba = .xba module source code from Calc
#	Territories library.
#
# Exit.	Basic/<xbamodule>/<xbamodule>Bas.txt = list of .bas block names within
#	<xbamodule>.bas
#
# Modification History.
# ---------------------
# 1/1/26.	wmk.	original; adapted from territory libraries GetBasList.
# Legacy mods.
# 8/21/23.	wmk.	*pathbase, *codebase unconditional.
# 8/22/23.	wmk.	*codebase used throughout; FLsara86777 added to comments.
# 6/22/23.	wmk.	original shell.
#
# P1=<xbamodule>
#
P1=$1
if [ -z "$P1" ];then
 echo "GetBasList <xbamodule> missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
export pathbase=$SUBSYS_BASE/Accounting/2026/Personal/Personal2026
export codebase=$pathbase
~/sysprocs/LOGMSG "  GetBasList $P1 - initiated from Terminal"
echo "  GetBasList - initiated from Terminal"
#procbodyhere
srcbase=$codebase/src/Basic/$P1
targbase=$codebase/src/Basic/$P1
targf1=Bas.txt
targfile=$P1$targf1
grep -e "//.*\.bas" $srcbase/$P1.bas | mawk -F "/" '{print $3}' > $TEMP_PATH/BasList.txt
mawk -F "." '{if(substr($1,1,1) == " ")print substr($1,2,99);else print $1}' \
 $TEMP_PATH/BasList.txt > $targbase/$targfile
#endprocbody
echo "  GetBasList complete."
echo "  List of .bas routines within $P1.bas on $targfile."
~/sysprocs/LOGMSG "  GetBasList complete."
# end GetBasList.sh
