#!/bin/bash
# CopyXBAoverBAS - Copy Personal2026 Import module .xba code over to Basic folder.
#	10/23/26.	wmk.
#
# Usage.	bash CopyXBAoverBAS.sh -h|<basmodule>
#
#	-h = only display CopyXBAoverBAS shell help
#	<basmodule> = filename of project source .bas to copy (e.g. Module1)
#
# Exit.	/Basic/<basmodule/<basmodule>.xba updated from Import/<basmodule>.xba
#
# Modification History.
# ---------------------
# 10/23/26. wmk.    modified for Windows 11.
# 1/3/26.	wmk.	updated for 2026.
# 1/1/26.	wmk.	(automated) UnKillShell to reinstate shell.
# 6/1/25.	wmk.	LOGMSG,s added for build tracking.
# 4/20/25.	wmk.	(automated) Modification History sorted.
# 4/20/25.	wmk.	-h option support. 
# 10/21/23.	wmk.	BankActivity path adjustments for GitHub/BankActivity. 
# 10/19/23.	wmk.	BankActivity path adjustments. 
# 9/17/23.	wmk.	Exit path corrected. 
# 8/23/23.	wmk.	ver2.0 change to use /src as parent folder. 
# 8/22/23.	wmk.	edited for FLsara86777; *codebase used throughout. 
# 8/13/23.	wmk.	*pathbase, *codebase unconditional; corrected to point to 
# 8/13/23.	 GitHub/Libraries-Project/MNcrwg44586.
# 6/25/23.	wmk.	original code; adpated from Territories. 
# 9/23/22.	wmk.	(automated) CB *codebase env var support. 
# 4/24/22.	wmk.	*pathbase* env var included. 
# 3/8/22.	wmk.	description clarified. 
# 3/7/22.	wmk.	original code. 
#
# P1=-h|<xbafile>
#
P1=$1
srcpath=$codebase/Import
targpath=$codebase/Basic/$P1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "CopyXBAoverBAS - Copy Personal2026 Import module .xba code over to Basic folder."
  printf "%s\n" "CopyXBAoverBAS.sh -h|<basmodule>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display CopyXBAoverBAS shell help"
  printf "%s\n" "  <basmodule> = filename of project source .bas to copy (e.g. Module1)"
  printf "%s\n" ""
  printf "%s\n" "Results: /Basic/<basmodule/<basmodule>.xba updated from Import/<basmodule>.xba"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "CopyXBAoverBAS.sh -h|<basmodule>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s\n" "CopyXBAoverBAS -h|<xbamodule> missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
#procbodyhere
cd $srcpath
if ! test -f $P1.bas;then
 printf "%s\n" "CopyXBAoverBAS $srcpath/$P1.bas not found for copy - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
if [ $srcpath/$P1.bas -nt $targpath/$P1.bas ];then
 cp -u $srcpath/$P1.bas $targpath
 printf "%s\n" "$P1.bas updated in /Basic folder."
 $sp/LOGMSG "  CopyXBAoverBAS - $P1.bas updated in /Basic folder from Import."
else
 printf "%s\n" "$srdpath/$P1.bas copy skipped - /Basic file is not older.**"
 $sp/LOGMSG "**$ CopyXBAoverBAS $srcpath/$P1.bas copy skipped - /Basic file is not older.**"
fi
#endprocbody
# end CopyXBAoverBAS
