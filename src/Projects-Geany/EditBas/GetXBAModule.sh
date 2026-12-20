#!/bin/bash
# GetXBAModule - Copy /BankActv2026 .bas macros module to Import folder.
#	10/23/26.	wmk.
#
# Usage. bash  GetXBAModule.sh  <xbamodule>
#
#	-h = only display GetXBAModule shell help
#	<xbamodule> = module name from library (e.g. Module1)
#
# Exit.	BankActv2026/<xbamodule>.bas copied to src/Import
#
# Modification History.
# ---------------------
# 10/23/26. wmk.    modified for Windows 11 system.
# 6/14/26.	wmk.	modified for BankActv2026.
# 1/3/26.	wmk.	updated for 2026.
# 1/1/26.	wmk.	modified to use *SUBSYS_BASE in paths.
# 1/1/26.	wmk.	(automated) UnKillShell to reinstate shell.
# 6/1/25.	wmk.	LOGMSG,s added for build tracking.
# 4/20/25.	wmk.	(automated) Modification History sorted.
# 4/20/25.	wmk.	-h option support. 
# 10/21/23.	wmk.	BankActivity path adjustments for GitHub/BankActivity. 
# 10/19/23.	wmk.	change file extension from .xba to .bas on source file; 
# 10/19/23.	wmk.	BankActivity path adjustments. 
# 10/19/23.	 source path is BankActivity/2022/Personal/BankActivity; parameter
# 10/19/23.	 check moved first. 
# 9/17/23.	wmk.	*folderbase corrected for HPPavilion; /src added to 
# 9/17/23.	 target path. 
# 8/23/23.	wmk.	ver2.0 change to use /src folder; bug fix *github 
# 8/23/23.	 corrected to *gitbase. 
# 8/22/23.	wmk.	edited for FLsara86777. 
# 8/13/23.	wmk.	edited for MNcrwg44586; *folderbase conditional. 
# 6/24/23.	wmk.	modified for FLsara86777. 
# 3/8/22.	wmk.	exit added if file not found error. 
# 3/7/22.	wmk.	original code.
#
# Notes. "xbamodule" is used since was originally coded to handle "exported"
# macro libraries (.xba files). For "local" .ods file macro code, there is no
# "library export" operation. Instead all the locally defined macros are copied
# from the Module(n) source code into a Modulex.bas file in the .ods,s source
# folder (e.g. BankActivity.ods has folder "BankActivity" in the Personal
# BankActivity folder.)
#
# P1=-h|<xbamodule>
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "GetXBAModule - Copy /BankActv2026 .bas macros module to Import folder."
  printf "%s\n" "GetXBAModule.sh  <xbamodule>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display GetXBAModule shell help"
  printf "%s\n" "  <xbamodule> = module name from library (e.g. Module1)"
  printf "%s\n" ""
  printf "%s\n" "Results: ./BankActv2026/<xbamodule>.bas copied to *BankActivity/src/Import"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "GetXBAModule.sh  <xbamodule>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s\n" "GetXBAModule -h|<xbamodule> missing parameter(s) - abandoned.**"
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
#procbodyhere
if ! test -s $pathbase/$P1.bas;then
 printf "%s\n" "pathbase = '$pathbase'"
 printf "%s\n" "**$P1.bas not found - exiting.**"
 $sp/LOGMSG "** GetXBAModule $P1.bas not found - exiting.**"
 exit 1
fi
if [ $pathbase/$P1.bas -ot \
  $codebase/Import/$P1.bas ];then
 printf "%s\n" "**$P1.bas copy skipped - Import/$P1.bas is newer.**"
 $sp/LOGMSG "** GetXBAModule $P1.bas copy skipped - Import/$P1.bas is newer.**"
else
 cp -uv $pathbase/$P1.bas \
   $codebase/Import/$P1.bas
 printf "%s\n" "$P1.bas copied to Import folder."
 $sp/LOGMSG "  GetXBAModule $P1.bas copied to Import folder."
fi
#endprocbody
# end GetXBAModule.sh.
