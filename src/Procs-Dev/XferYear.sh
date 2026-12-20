#!/bin/bash
# XferYear.sh - Transfer folder files into new accounting year.
#	12/11/25.	wmk.
#
# Usage. bash  XferYear.sh -h|<year>
#
#	-h = only display XferYear shell help
#	<year> = year to initialize
#
# Entry. *curr_yr = current year 
#	Accounting/<year> subfolders exist
#
# Dependencies.
#
# Exit.	Accounting/*curr_yr subfolder contents copied into <year>.
#
# Modification History.
# ---------------------
# 12/11/25.	wmk.	original.
#
# P1=<year>
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "XferYear - Transfer folder files into new accounting year."
  printf "%s\n" "XferYear.sh <year>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display XferYear shell help"
  printf "%s\n" "  <year> = year to initialize"
  printf "%s\n" ""
  printf "%s\n" "Results: Accounting/*curr_yr subfolder contents copied into <year>."
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "XferYear.sh <year>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s" "XferYear.sh <year>"
 printf "%s\n" " missing parameter(s) - abandoned."
 exit 1
fi
~/sysprocs/LOGMSG "  XferYear $P1 - initiated from Terminal"
printf "%s\n" "  XferYear - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
projpath=~/Accounting/Procs-Dev
pushd . > /dev/null
cd ~/Accounting/$P1
$projpath/Listdirs.sh | sed '/complete./d' | gawk '{print }' > $TEMP_PATH/yearfolders.txt
#cat $TEMP_PATH/yearfolders.txt
#printf "see *t/yearfolders.txt for Accounting subfolders."
#exit 0
gawk '{print $2}' $TEMP_PATH/yearfolders.txt > $TEMP_PATH/newfolders.txt
# loop on newfolders.txt, copying folders
if test -s $TEMP_PATH/newfolders.txt;then
 file=$TEMP_PATH/newfolders.txt
 while read -e;do
   printf "%s\n" "  copying $curr_yr/$REPLY.."
   cp -pv ../$curr_yr/$REPLY/* ./$REPLY	   
 done < $file
else
 printf "%s\n" " ** no folders $P1 to copy into.. - exiting."
 popd > /dev/null
 exit 0
fi	# have folders list
popd > /dev/null
#endprocbody
printf "%s\n" "  XferYear complete."
~/sysprocs/LOGMSG "  XferYear $P1  complete."
# end XferYear.sh
