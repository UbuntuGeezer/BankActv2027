#!/bin/bash
# ListDwnldFields.sh - List transaction download fields.
#	12/10/26.	wmk.
#
# Usage. bash  ListDwnldFields.sh -h|<basimport>
#
#	-h = only display ListDwnldFields shell help
#   <basimport> = .bas import source code (.bas ext assumed)
#
# Entry. <basimport>.bas = import source code (e.g. ImportWF) 
#
# Exit. download fields comments displayed from <basimport>.bas
#
# Modification History.
# ---------------------
# 12/10/26.	wmk.	original.
#
# Notes. 
#
# P1=h|
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ListDwnldFields - List transaction download fields."
  printf "%s\n" "ListDwnldFields.sh -h|<basimport>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ListDwnldFields shell help"
  printf "%s\n" "  <basimport> = .bas import source code (.bas ext assumed)"
  printf "%s\n" ""
  printf "%s\n" "Results: download fields comments displayed from <basimport>.bas"
  printf "%s\n" ""
  # read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 else
  printf "%s" "ListDwnldFields.sh -h|<basimport>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  # read -p "Enter ctrl-c to remain in Terminal: "
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s" "ListDwnldFields.sh -h|<basimport>"
 printf "%s\n" " missing parameter(s) - abandoned."
 exit 1
fi
$sp/LOGMSG "  ListDwnldFields - initiated from Terminal"
printf "%s\n" "  ListDwnldFields - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . $sp/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
pushd . > /dev/null
 sed -n '/download columns/,/''\/\/$/p' $P1.bas
popd > /dev/null
$sp/LOGMSG "  ListDwnldFields $P1 $P2 complete."
#endprocbody
printf "%s\n" "  ListDwnldFields complete."
# end ListDwnldFields.sh
