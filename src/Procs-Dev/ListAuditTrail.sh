#!/bin/bash
# ListAuditTrail.sh - List audit trail from <audit-csv> for <acct>.
#	3/8/26.	wmk.
#
# Usage. bash  ListAuditTrail.sh -h|<crit> [<audit-csv>] [--col <colnum>]
#
#	-h = only display ListAuditTrail shell help
#	<crit> = criteria to list audit trail for
#	<audit-csv> = (optional) filename of GL transactions (ext. included)
#	  default = AuditTrail.csv
#	--col <colnum> = (optional) GL column number on which to match 1..n
#	  default <colnum> = 5 (COA account)
#
# Exit. all transactions containing <crit> are listed from <audit-csv>
#
# Modification History.
# ---------------------
# 3/8/26.	wmk.	original.
#
# Notes. The <audit-csv> contains GL transactions that are assumed to be
# double entries. If the <acct> is found in either line of an entry, both lines
# of the transaction are output.
#
# P1=-h|<acct>, [P2=<audit-csv>], [P3P4=--col <colnum>]
#
P1=$1
P2=$2
P3=${3,,}
P4=$4
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ListAuditTrail - List audit trail from <audit-csv> for <acct>."
  printf "%s\n" "ListAuditTrail.sh -h|<acct> [<audit-csv>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ListAuditTrail shell help"
  printf "%s\n" "  <acct> = COA account number to list audit trail for"
  printf "%s\n" "  <audit-csv> = (optional) filename of GL transactions (ext. included)"
  printf "%s\n" "    default = AuditTrail.csv"
  printf "%s\n" "  --col <colnum> = (optional) GL column number on which to match 1..n"
  printf "%s\n" "    default <colnum> = 5 (COA account)"
  printf "%s\n" ""
  printf "%s\n" "Results: all transactions containing <crit> are listed from <audit-csv>"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "ListAuditTrail.sh -h|<crit> [<audit-csv>] [--col <colnum>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s" "ListAuditTrail.sh -h|<acct> [<audit-csv>] [--col <colnum>"
 printf "%s\n" " missing parameter(s) - abandoned."
 exit 1
fi
if [ -z "$P2" ];then
 P2=AuditTrail.csv
fi
# process --col argument, if present.
args=("$@")
nargs=${#args[@]}
printf "%s\n" "nargs = '$nargs'"
scancol=5
if [ $nargs -eq 4 ];then
 if [ $P3 == "--col" ];then
  scancol=$P4
 else
  printf "%s" "ListAuditTrail.sh -h|<crit> [<audit-csv>] [--col <colnum>]"
  printf "%s\n" " unrecognized option '$P3' - exiting."
  exit 1
 fi	# have P3 == '--col
fi	# have --col <colnum>
$sp/LOGMSG "  ListAuditTrail - initiated from Terminal"
printf "%s\n" "  ListAuditTrail - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . $sp/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
thisproj=~/Accounting/Procs-Dev
pushd . > /dev/null
gawk -F ";" -v crit="$P1" -v scol=$scancol -f $thisproj/gawkaudit.txt $P2
popd > /dev/null
#endprocbody
printf "%s\n" "  ListAuditTrail complete."
$sp/LOGMSG "  ListAuditTrail $P1 $P2 complete."
# end ListAuditTrail.sh
