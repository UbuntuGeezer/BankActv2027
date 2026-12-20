#!/bin/bash
# ListExtSince.sh - List files with name extension where date >= P1/P2.
#	7/27/25.	wmk.
#
# Usage. bash  ListExtSince.sh -h|<mm> <day> <path> <ext> [yr]
#
#	-h = only display ListExtSince shell help
#	<month> = two-digit month
#	<day> = two-digit day of month
#	<path> = filepath
#	<ext> = filename extension (e.g. .csv)
#	[yr] = (optional) 2-digit year
#		default = current year 
#
# Exit. files with filename extension modified since <mm> <dd> are listed.
#
# Modification History.
# ---------------------
# 7/27/25.	wmk.	-h option support.
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 1/1/25.	wmk.	add <yr> parameter.
# 10/17/24.	wmk.	original. adapted from ListSince.sh
#
# P1=month, P2=day, P3=<path>, P4=<ext>, [P5=<yr>]
#
P1=$1
P2=$2
P3=$3
P4=$4
P5=$5
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ListExtSince - List files with name extension where date >= P1/P2."
  printf "%s\n" "ListExtSince.sh -h|<mm> <day> <path> <ext> [yr]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ListExtSince shell help"
  printf "%s\n" "  <month> = two-digit month"
  printf "%s\n" "  <day> = two-digit day of month"
  printf "%s\n" "  <path> = filepath"
  printf "%s\n" "  <ext> = filename extension (e.g. .csv)"
  printf "%s\n" "  [yr] = (optional) 2-digit year"
  printf "%s\n" "    default = current year "
  printf "%s\n" ""
  printf "%s\n" "Results: files with filename extension modified since <mm> <dd> are listed."
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "ListExtSince.sh -h|<mm> <day> <path> <ext> [yr]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ] || [ -z "$P2" ] || [ -z "$P3" ] || [ -z "$P4" ];then
 printf "%s\n" "ListExtSince.sh -h|<mm> <day> <path> <ext> [yr]"
 printf "%s\n" " missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
if [ -z "$P3" ];then P3=$PWD;fi
#procbodyhere
pushd ./ > /dev/null
projpath=$codebase/Procs-Dev
sed "s?month?$P1?g;s?dday?$P2?g" $projpath/awkSince.txt > $projpath/awkSinceDirs.txt
if test -f $TEMP_PATH/ListSince.txt;then rm $TEMP_PATH/ListSince.txt;fi
if test -f $TEMP_PATH/longlist.txt;then rm $TEMP_PATH/longlist.txt;fi
ls -lh $P3 > $TEMP_PATH/ListSince.txt
# assume year is current year.
if [ -z "$TODAY" ];then
 lclmonth=$P1
 . $procpath/SetToday.sh -v
 P1=$lclmonth
fi
if [ -z "$P5" ];then
  yr=${TODAY:2:2}
else
 yr=$P5
fi
mawk -v year=$yr -f $projpath/awkSinceDirs.txt $TEMP_PATH/ListSince.txt > $TEMP_PATH/longlist.txt
mawk -F "/" "/\\$P4/{print $NF}" $TEMP_PATH/longlist.txt
popd > /dev/null
#endprocbody
echo "ListExtSince $P1 $P2 $P3 $P4 $P5 complete."
#end ListExtSince
