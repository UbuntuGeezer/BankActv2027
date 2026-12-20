#!/bin/bash
# RevRepoEnv.sh - Revert repository environment vars.
#	10/23/26.	wmk.
#
# Usage. bash  RevRepoEnv.sh [-h]
#
#	-h = only display RevRepoEnv shell help
#
# Exit. *codebase, *pathbase, *b set to *old_b, *old_codebase, *old_pathbase.
#
# Modification History.
# ---------------------
# 10/23/26.	wmk.	original.
#
# P1=h|
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "RevRepoEnv - Revert repository environment vars."
  printf "%s\n" "RevRepoEnv.sh [-h]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display RevRepoEnv shell help"
  printf "%s\n" ""
  printf "%s\n" "Results: *codebase, *pathbase, *b set to *old_b, *old_codebase, *old_pathbase"
  printf "%s\n" ""
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 else
  printf "%s" "RevRepoEnv.sh [-h]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 1
 fi		# have -h
fi	# have -
bashenv=$-
case $bashenv in
*i*)
 $sp/LOGMSG "  RevRepoEnv - initiated from Terminal"
 printf "%s\n" "  RevRepoEnv - initiated from Terminal"
 printf "%s\n" " RevRepoEnv reverting *b, *codebase, *pathbase environment vars.."
 ;;
*)
 printf "%s\n" "** RevRepoEnv must be executed in current shell - use . ./RevRepoEnv.sh"
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
;;
esac
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . $sp/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
pushd . > /dev/null
b=$old_b
codebase=$old_codebase
pathbase=$old_pathbase
printf "%s\n" " now source $codebase/Procs-Dev/folders.sh to restore folder shortcuts."
popd > /dev/null
$sp/LOGMSG "  RevRepoEnv $P1 $P2 complete."
#endprocbody
printf "%s\n" "  RevRepoEnv complete."
# end RevRepoEnv.sh
