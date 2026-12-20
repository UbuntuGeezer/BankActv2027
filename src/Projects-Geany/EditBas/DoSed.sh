#!/bin/bash
# DoSed.sh - Run *sed to fix Make..Bas.tmp > Make..Bas.
#	6/15/26.	wmk.
#
# Usage. bash DoSed.sh -h|<basmodule> <modfile>
#
#	-h = only display DoSed shell help
#	<basmodule> = name of .bas module to extract
#	<modfile> = .bas from which to extract; (e.g. Module1)
#
# Exit. *projpath/sedextbas.tmp > sedextbas.txt
#		*projpath/awkxba2xba1.tmp > awkxba2xba1.txt
#		*projpath/MakeExtractBas.tmp >  $projpath/MakeExtractBas
#		*projpath/MakeDeleteXBAbas.tmp >  $projpath/MakeDeleteXBAbas
#		*projpath/MakeReplaceBas.tmp >  $projpath/MakeReplaceBas
#
# Modification History.
# ----------------------
# 6/15/26.	wmk.	missing *projpath qualifiers added in sed,s.
# 1/1/26.	wmk.	updated for 2026.
# 1/1/26.	wmk.	(automated) UnKillShell to reinstate shell.
# 6/1/25.	wmk.	LOGMSG,s added for build tracking.
# 4/20/25.	wmk.	(automated) Modification History sorted.
# 4/20/25.	wmk.	-h option support. 
# 10/21/23.	wmk.	BankActivity adjustments for GitHub/BankActivity. 
# 10/19/23.	wmk.	BankActivity path adjustments; <modfile> parameter is name of 
# 10/19/23.	 <modfile>.bas containing macro definitions. 
# 8/13/23.	wmk.	edited for MNcrwg44586; change to *sed from *awk for 
# 8/13/23.	 extraction from .xba file. 
# 6/25/23.	wmk.	*projpath corrected. 
# 6/24/23.	wmk.	modified for FLsara86777; added awkxba2xba1.tmp to edits. 
# 3/8/22.	wmk.	original code. 
#
# Notes. <modfile>.bas "blocks" macros with "macro-name.bas" and "/**/" lines.
#
# P1=-h|<basmodule>, P2=<modfile>
#
P1=$1
P2=$2
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "DoSed - Run *sed to fix Make..Bas.tmp > Make..Bas."
  printf "%s\n" "DoSed.sh -h|<basmodule> <modfile>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display DoSed shell help"
  printf "%s\n" "  <basmodule> = name of .bas module to extract"
  printf "%s\n" "  <modfile> = .bas from which to extract; (e.g. Module1)"
  printf "%s\n" ""
  printf "%s\n" "Results: *projpath/sedextbas.tmp > sedextbas.txt"
  printf "%s\n" "  *projpath/awkxba2xba1.tmp > awkxba2xba1.txt"
  printf "%s\n" "   *projpath/MakeExtractBas.tmp >  $projpath/MakeExtractBas"
  printf "%s\n" "   *projpath/MakeDeleteXBAbas.tmp >  $projpath/MakeDeleteXBAbas"
  printf "%s\n" "   *projpath/MakeReplaceBas.tmp >  $projpath/MakeReplaceBas"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "DoSed.sh -h|<basmodule> <modfile>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ] || [ -z "$P2" ];then
 printf "%s\n" "DoSed -h|<basmodule> <modfile> missing parameter(s) - abandoned."
 exit 1
 read -p "Enter ctrl-c to remain in Terminal: "
fi
#procbodyhere
projpath=$codebase/Projects-Geany/EditBas
printf "%s\n" $PWD
printf "%s\n" "s?<basmodule>?$P1?g" > $projpath/sedatives.txt 
printf "%s\n" "s?<xbafile>?$P2?g" >> $projpath/sedatives.txt
#printf "%s\n" "s?<basmodule>?$P1?g" > $projpath/sedatives.txt
#printf "%s\n" "s?<modfile>?$P2?g" >> $projpath/sedatives.txt
sed -f $projpath/sedatives.txt  $projpath/sedextbas.tmp > $projpath/sedextbas.txt
sed -f $projpath/sedatives.txt  $projpath/awkxba2xba1.tmp > $projpath/awkxba2xba1.txt
sed -f $projpath/sedatives.txt  $projpath/MakeExtractBas.tmp >  $projpath/MakeExtractBas
sed -f $projpath/sedatives.txt  $projpath/MakeDeleteXBAbas.tmp >  $projpath/MakeDeleteXBAbas
sed -f $projpath/sedatives.txt  $projpath/MakeReplaceBas.tmp >  $projpath/MakeReplaceBas
printf "%s\n" "DoSed (EditBas) $P1 $P2 complete."
~/sysprocs/LOGMSG "DoSed (EditBas) $P1 $P2 complete."
#endprocbody
# end DoSed.sh
