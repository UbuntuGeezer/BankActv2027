#!/bin/bash
# ListExtBefore.sh - List files with name extension where date < P1/P2.
#	7/27/25.	wmk.
#
# Usage. bash  ListExtBefore.sh -h|<mm> <day> <path> [<year>] [<ext>]
#
#	-h = only display ListExtBefore shell help
#	<month> = two-digit month
#	<day> = two-digit day of month
#	<path> = (optional) filepath
#	<year> = (optional) year of date limit
#	  default = *curr_yr
#	<ext> = (optional) filename extension
#	  default = .csv
#
# Exit. files with (optional) filename extension modified before <mm> <dd> are listed.
#
# Modification History.
# ---------------------
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 4/20/25.	wmk.	*projpath made absolute to FLsara86777cb for use from other
# 4/20/25.	 subsystems (e.g. Accounting).
# 3/24/25.	wmk.	<year> param added; <ext> made optional; document <path>
# 3/24/25.	 as optional.
# 3/13/25.	wmk.	-h option added.
# 3/13/25.	wmk.	(automated) build level 4.0.13.
# 10/17/24.	wmk.	original. adapted from ListExtSince.sh
#
# P1=-h|month, P2=day, P3=<year>, [P4=<path>], [P5=<ext>]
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
  printf "%s\n" "ListExtBefore - List files with (optional) nameextension where date < P1/P2."
  printf "%s\n" "ListExtBefore -h|<mm> <dd> [<year>] [<path>] [<ext>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ListExtBefore shell help"
  printf "%s\n" "  <mm> = month cutoff"
  printf "%s\n" "  <dd> = day cutoff"
  printf "%s\n" "  <year> = (optional) year cutoff"
  printf "%s\n" "    default = *curr_yr"
  printf "%s\n" "  <path> = (optional) path to search files on"
  printf "%s\n" "    default = *PWD"
  printf "%s\n" "  <ext> = (optional) file extension to search for"
  printf "%s\n" "    default = .csv"
  printf "%s\n" ""
  printf "%s\n" "Results: files with optional <ext> extension modified before <mm> <dd> listed."
  printf "%s\n" ""
  exit 0
 else
  printf "%s\n" "ListExtBefore -h|<mm> <dd> [<year>] [<path>] [<ext>] unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ] || [ -z "$P2" ];then
 printf "%s\n" "ListExtBefore -h|<mm> <dd> [<year>] [<path>] [<ext>] missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
if [ -z "$P4" ];then P4=$PWD;fi
#procbodyhere
pushd ./ > /dev/null
projpath=$gitpath/TerrCode86777/FLsara86777cb/Procs-Dev
if [ -z "$3" ];then
 yr=${TODAY:0:4}
else
 yr=$3
fi
sed "s?month?$P1?g;s?dday?$P2?g;s?year?$yr?g" $projpath/awkBefore.txt \
 > $projpath/awkBeforeDirs.txt
if test -f $TEMP_PATH/ListSince.txt;then rm $TEMP_PATH/ListSince.txt;fi
if test -f $TEMP_PATH/longlist.txt;then rm $TEMP_PATH/longlist.txt;fi
ls -lh $P4 > $TEMP_PATH/ListSince.txt
# assume year is current year.
if [ -z "$TODAY" ];then
 lclmonth=$P1
 . $procpath/SetToday.sh -v
 P1=$lclmonth
fi
mawk -f $projpath/awkBeforeDirs.txt $TEMP_PATH/ListSince.txt > $TEMP_PATH/longlist.txt
if [ -z "$P5" ];then
 cat $TEMP_PATH/longlist.txt
else
 mawk -F "/" "/\\$P5/{print $NF}" $TEMP_PATH/longlist.txt
fi
popd > /dev/null
#endprocbody
printf "%s\n" "ListExtBefore $P1 $P2 $P3 $P4 $P5 complete."
#end ListExtBefore
