#!/bin/bash
# WhereAmI.sh - Display current repository name.
#	5/4/26.	wmk.
#
# Usage. bash  WhereAmI.sh [-h]
#
#	-h = (optional) only display WhereAmI shell help
#
# Exit. *SYSID displayed 
#   *PWD displayed
#   if BRANCH* exists, displayed at Terminal
#   git st branch name displayed at Terminal
#
# Modification History.
# ---------------------
# 5/4/26.	wmk.	original.
#
# no parameters.
#
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "WhereAmI - Display current repository name."
  printf "%s\n" "WhereAmI [-h]"
  printf "%s\n" ""
  printf "%s\n" "  -h = (optional) only display WhereAmI shell help"
  printf "%s\n" ""
  printf "%s\n" "Results: *SYSID displayed "
  printf "%s\n" "  *PWD displayed"
  printf "%s\n" "  if BRANCH* exists, displayed at Terminal"
  printf "%s\n" "  git st branch name displayed at Terminal"
  printf "%s\n" ""
  exit 0
 else
  printf "%s\n" "WhereAmI -h|<mm> <dd> unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
$sp/LOGMSG "  WhereAmI - initiated from Terminal"
printf "%s\n" "  WhereAmI - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . $sp/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
pushd . > /dev/null
printf "%s\n" "SYSID = '$SYSID'"
printf "%s\n" "PWD = '$PWD'"
if test -f "BRANCH*";then
 ls BRANCH*
fi
git st > $TEMP_PATH/gitstatus.txt
sed -n '/On branch/p' $TEMP_PATH/gitstatus.txt
popd > /dev/null
#endprocbody
printf "%s\n" "  WhereAmI complete."
$sp/LOGMSG "  WhereAmI complete."
# end WhereAmI.sh
