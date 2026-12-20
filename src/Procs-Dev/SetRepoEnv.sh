#!/bin/bash
# SetRepoEnv.sh - Set repository environment vars.
#	10/23/26.	wmk.
#
# Usage. bash  SetRepoEnv.sh -h|<p1> <p2>
#
#	-h = only display SetRepoEnv shell help
#   <p1> = parameter 1
#   <p2> = parameter 2
#
# Entry. 
#
# Dependencies.
#
# Exit. *codebase, *pathbase, *b set to point to repository folders
#   reminder for BankActv/src/Procs-Dev/folders.sh to be executed
#
# Modification History.
# ---------------------
# 10/23/26.	wmk.	original.
#
# Notes. 
#
# P1=h|
#
P1=$1
#P2=$2
#if [ -z "$P1" ] || [ -z "$P2" ];then
# printf "%s\n" "SetRepoEnv -h|<p1> <p2> missing parameter(s) - abandoned."
# exit 1
#fi
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "SetRepoEnv - ."
  printf "%s\n" "SetRepoEnv -h|<p1> <p2> missing parameter(s) - abandoned."
  printf "%s\n" ""
  printf "%s\n" "  -h = only display SetRepoEnv shell help"
  printf "%s\n" "  <p1> = param1 description"
  printf "%s\n" "  <p2> = param2 description"
  printf "%s\n" ""
  printf "%s\n" "Results:"
  printf "%s\n" ""
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 else
  printf "%s\n" "SetRepoEnv -h|<p1> <p2> unrecognized option '$P1' - exiting."
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 1
 fi		# have -h
fi	# have -
bashenv=$-
case $bashenv in
*i*)
 $sp/LOGMSG "  SetRepoEnv - initiated from Terminal"
 printf "%s\n" "  SetRepoEnv - initiated from Terminal"
 printf "%s\n" " SetRepoEnv setting *b, *codebase, *pathbase environment vars.."
 ;;
*)
 printf "%s\n" "** SetRepoEnv must be executed in current shell - use . ./SetRepoEnv.sh"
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
old_b=$b
old_codebase=$codebase
old_pathbase=$pathbase
b=$installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/src/Procs-Dev
codebase=$installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/src
pathbase=$installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026
printf "%s\n" " execute folders.sh for path shortcuts."
popd > /dev/null
$sp/LOGMSG "  SetRepoEnv $P1 $P2 complete."
#endprocbody
printf "%s\n" "  SetRepoEnv complete."
# end SetRepoEnv.sh
