#!/bin/bash
# SetLibbase.sh - Set *libbase to Accounting/BankActivity.
#	6/1/25.	wmk.
#
# Usage. bash  SetLibbase.sh [-h]
#
#	-h = (optional) only display SetLibbase shell help
#
# Exit.	*libbase = ~/Accounting/BankActivity
#
# Modification History.
# ---------------------
# 6/1/25.	wmk.	original.
#
# [P1=-h]
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "SetLibbase - Set *libbase to Accounting/BankActivity."
  printf "%s\n" "SetLibbase.sh []-h"
  printf "%s\n" ""
  printf "%s\n" "  -h = (optional) only display SetLibbase shell help"
  printf "%s\n" ""
  printf "%s\n" "Results:"
  printf "%s\n" ""
  exit 0
 else
  printf "%s\n" "SetLibbase -h|<mm> <dd> unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
~/sysprocs/LOGMSG "  SetLibbase - initiated from Terminal"
printf "%s\n" "  SetLibbase - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
pushd . > /dev/null
export libbase=$codebase/BankActivity
popd > /dev/null
#endprocbody
printf "%s\n" "  SetLibbase complete."
~/sysprocs/LOGMSG "  SetLibbase complete."
# end SetLibbase.sh
