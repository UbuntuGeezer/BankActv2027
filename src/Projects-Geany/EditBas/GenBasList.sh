#!/bin/bash
# GenBasList.sh - Generate list of .bas block names from <modfile>.bas.
#	10/23/26.	wmk.
#
# Usage. bash GenBasList.sh -h|<modfile>
#
#	-h = only display GenBasList shell help
#	<modfile> = .bas from which to extract block names; (e.g. Module2)
#
# Exit. BankActv2026/src/Basic/<modfile>/<modfile>Bas.txt = list of .bas block names.
#
# Modification History.
# ----------------------
# 10/23/26. wmk.    modified for Windows 11 BankActv2026 submodule. 
# 1/3/26.	wmk.	original.
# Legacy mods.
# 6/1/25.	wmk.	LOGMSG,s added for build tracking.
# 4/20/25.	wmk.	(automated) Modification History sorted.
# 4/20/25.	wmk.	-h option support. 
# 10/21/23.	wmk.	BankActivity path adjusments for GitHub/BankActivity. 
# 10/19/23.	wmk.	original code; adapted from DoSed. 
# 8/31/23.	wmk.	modified for HPPavilion branch; *folderbase corrected. 
# 8/23/23.	wmk.	ver2.0 change to use /src as parent folder. 
# 8/21/23.	wmk.	modified for FLsara86777; Exit conditions documented. 
# 8/13/23.	wmk.	edited for MNcrwg44586; change to *sed from *awk for 
# 8/13/23.	 extraction from .xba file.
# 6/25/23.	wmk.	*projpath corrected. 
# 6/24/23.	wmk.	modified for FLsara86777; added awkxba2xba1.tmp to edits. 
# 3/8/22.	wmk.	original code. 
#
# Notes. <modfile>.bas "blocks" macros with "macro-name.bas" and "/**/" lines.
#
# P1=-h|<modfile>
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "GenBasList - Generate list of .bas block names from <modfile>.bas."
  printf "%s\n" "GenBasList.sh -h|<modfile>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display GenBasList shell help"
  printf "%s\n" "  <modfile> = .bas from which to extract block names; (e.g. Module2)"
  printf "%s\n" ""
  printf "%s\n" "Results: BankActv2026/src/<modfile>/<modfile>Bas.txt = list of .bas block names."
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "GenBasList.sh -h|<modfile>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 echo "GenBasList -h|<modfile> missing parameter(s) - abandoned."
 exit 1
 read -p "Enter ctrl-c to remain in Terminal: "
fi
#
#procbodyhere
projpath=$codebase/Projects-Geany/EditBas
echo $PWD
suffx=Bas.txt
sed -n '/\.bas/p'  $codebase/Basic/$P1/$P1.bas > $TEMP_PATH/$P1$suffx
gawk -f $projpath/awkgenlist.txt $TEMP_PATH/$P1$suffx > $codebase/Basic/$P1/$P1$suffx
echo "GenBasList (EditBas) $P1 $P2 complete."
~/sysprocs/LOGMSG " GenBasList (EditBas) $P1 $P2 complete."
#endprorocbody
# end GenBasList.sh
