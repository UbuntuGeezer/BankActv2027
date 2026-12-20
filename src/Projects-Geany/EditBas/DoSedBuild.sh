#!/bin/bash
# DoSedBuild.sh - Run sed to fix BankActv2026 MakeBuildLib.tmp > MakeBuildLib.
#	6/16/26.	wmk.
#
# Usage. bash DoSedBuild.sh -h|<xbafile>
#
#	-h = only display DoSedBuild shell help
#	<xbafile> = .bas to build
#
# Entry. *projpath/MakeBuildLib.tmp = MakeBuildLib template
#		contains line with 'insertbaslist'
#
# Exit.	*pathbase/Basic/<xbafile>/MakeBuildLib = makefile to build
#			<xbafile>.xba
#
# Modification History.
# ----------------------
# 6/16/26.	wmk.	modified for BankActv2026 from Personal2026.
# 1/1/26.	wmk.	updated for 2026.
# 1/1/26.	wmk.	(automated) UnKillShell to reinstate shell.
# 6/1/25.	wmk.	LOGMSG,s added for build tracking.
# 4/20/25.	wmk.	(automated) Modification History sorted.
# 4/20/25.	wmk.	-h option support. 
# 10/24/23.	wmk.	BankActivity paths adjusted for BankActivity/BankActivity. 
# 10/21/23.	wmk.	BankActivity paths adjusted for GitHub/BankActivity. 
# 10/19/23.	wmk.	parameter checking moved to start. 
# 10/19/23.	wmk.	Account paths adjusted. 
# 8/31/23.	wmk.	*folderbase definition made unconditional for HPPavilion 
# 8/31/23.	 branch of project. 
# 8/24/23.	wmk.	ver2.0 mods for using /src as parent folder. 
# 8/22/23.	wmk.	modified for FLsara86777 libary. 
# 8/21/23.	wmk.	*codebase, *pathbase corrected and unconditional; 
# 8/21/23.	 MNcrwg44586 added to comments. 
# 6/27/23.	wmk.	*mawk changed to *gawk; awkbaslist1 added. 
# 6/25/23.	wmk.	original code; edited for FLsara86777 library; mod to 
# 6/25/23.	 rebuild <xbafile>Bas.txt to account for new .bas files. 
# 6/20/23.	wmk.	original code; adapted from DoSed for Territories. 
# 9/23/22.	wmk.	(automated) CB *codebase env var support. 
# 4/24/22.	wmk.	*pathbase* env var included. 
# 3/8/22.	wmk.	original code.
#
# P1=-h|<xbafile>
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "DoSedBuild - Run sed to fix BankActv2026 MakeBuildLib.tmp > MakeBuildLib."
  printf "%s\n" "DoSedBuild.sh -h|<xbafile>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display DoSedBuild shell help"
  printf "%s\n" "  <xbafile> = .bas to build"
  printf "%s\n" ""
  printf "%s\n" "Results: *codebase/Basic/<xbafile>/MakeBuildLib = makefile to build"
  printf "%s\n" "   <xbafile>.xba"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "DoSedBuild.sh -h|<xbafile>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s\n" "EditBas/DoSedBuild -h|<xbafile> missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
printf "%s\n" "** WARNING: Ensure that any NEW .bas files have been added into"
printf "%s\n" " <xbafile>Bas.txt (MakeAddBas) before continuing..."
read -p "  OK to continue (y/n)? "
yn=${REPLY^^}
if [ "$yn" != "Y" ];then
 printf "%s\n" "DoSedBuild abandoned at user request."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 0
fi
#procbodyhere
projpath=$codebase/Projects-Geany/EditBas
targpath=$codebase/Basic/$P1
fsuffx=Bas
gawk -f $projpath/awkbaslist.txt $targpath/$P1$fsuffx.txt > $TEMP_PATH/baslistvar.txt
printf '%s\n' "export last_line=\\" > $TEMP_PATH/scratch.sh
wc -l $TEMP_PATH/baslistvar.txt | mawk '{print $1}' >> $TEMP_PATH/scratch.sh
#cat scratch.sh
chmod +x $TEMP_PATH/scratch.sh
. $TEMP_PATH/scratch.sh
#read -p "Enter ctrl-c to exit DoSedBuild: "
gawk -v endline=$last_line -f $projpath/awkbaslist1.txt $TEMP_PATH/baslistvar.txt > baslistvar.txt
#read -p "Enter ctrl-c to exit DoSedBuild: "
sed '/insertbaslist/r baslistvar.txt' $projpath/MakeBuildLib.tmp > $targpath/MakeBuildLib
sed -i "s?<xbafile>?$P1?g" $targpath/MakeBuildLib
#mawk -f $projpath/awkbaslist.txt $projpath/MakeBuildLib.tmp \
#  > $targpath/MakeBuildLib 
#printf "%s\n" "s?<xbafile>?$P1?g" > $projpath/sedatives.txt
#sed -i -f $projpath/sedatives.txt  $targpath/MakeBuildLib
printf "%s\n" "DoSedBuild $P1 complete."
$sp/LOGMSG " EditBas/DoSedBuild $P1 complete."
#endprocbody
# end DoSedBuild.sh
