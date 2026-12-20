#!/bin/bash
# RawToCSV.sh - Convert multiline raw text to .csf file.
#	3/28/26.	wmk.
#
# Usage. bash  RawToCSV.sh -h|<source> <lc> <targ> [<sep>]
#
#	-h = only display RawToCSV shell help
#	<source> = source text file
#	<lc> = source lines per csv record
#	<targ> = target .csv file (include .ext)
#	<sep> = (optional) field separator in <targ>
#	  default = ';'
#
# Exit. <source> converted to <targ> .csv records using <sep> field separator
#
# Modification History.
# ---------------------
# 3/28/26.	wmk.	original.
#
# Notes. 
#
# P1=h|<source>, P2=<lc>, P3=<targ>, [P4=<sep>]
#
P1=$1
P2=$2
P3=$3
P4=$4
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "RawToCSV.sh - <description>."
  printf "%s\n" "RawToCSV.sh -h|<source> <lc> <targ> [<sep>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display RawToCSV.sh shell help"
  printf "%s\n" "  <source> = source text file"
  printf "%s\n" "  <lc> = source lines per csv record"
  printf "%s\n" "  <targ> = target .csv file (include .ext)"
  printf "%s\n" "  <sep> = (optional) field separator in <targ>"
  printf "%s\n" "    default = ';'"
  printf "%s\n" ""
  printf "%s\n" "Results: <source> converted to <targ> .csv records using <sep> field separator"
  printf "%s\n" ""
  # read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 else
  printf "%s" "RawToCSV.sh -h|<source> <lc> <targ> [<sep>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  # read -p "Enter ctrl-c to remain in Terminal: "
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ] || [ -z "$P2" ] || [ -z "$P3" ];then
 printf "%s" "RawToCSV.sh -h|<source> <lc> <targ> [<sep>]"
 printf "%s\n" " missing parameter(s) - abandoned."
 exit 1
fi
sep=";"
if [ ! -z "$P4" ];then
 sep="$P4"
fi
$sp/LOGMSG "  RawToCSV.sh $P1 $P2 $P3 $P4 - initiated from Terminal"
printf "%s\n" "  RawToCSV.sh - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 $lclp1=P1
 . $sp/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
pushd . > /dev/null
gawk -v jlc=$P2 -v sep="$sep" -f awkjoinlines.txt $P1
popd > /dev/null
#endprocbody
printf "%s\n" "  RawToCSV.sh complete."
$sp/LOGMSG "  RawToCSV.sh $P1 $P2 $P3 $P4 complete."
# end RawToCSV.sh.sh
