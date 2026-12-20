#!/bin/bash
# InitYear.sh - Initialize folders in new accounting year.
#	12/11/25.	wmk.
#
# Usage. bash  InitYear.sh -h|<year>
#
#	-h = only display InitYear shell help
#	<year> = year to initialize
#
# Entry. *curr_yr = current year 
#
# Exit.	Accounting/<year> folders initialized.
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
  printf "%s\n" "InitYear - Initialize folders in new accounting year."
  printf "%s\n" "InitYear.sh -h|<year>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display InitYear shell help"
  printf "%s\n" "  <year> = year to initialize"
  printf "%s\n" ""
  printf "%s\n" "Results: Accounting/<year> folders initialized."
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "InitYear.sh -h|<year>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s" "InitYear.sh -h|<year>"
 printf "%s\n" " missing parameter(s) - abandoned."
 exit 1
fi
~/sysprocs/LOGMSG "  InitYear $P1 - initiated from Terminal"
printf "%s\n" "  InitYear - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
projpath=~/Accounting/Procs-Dev
pushd . > /dev/null
cd ~/Accounting
$projpath/Listdirs.sh | sed '/complete./d' | gawk '{print }' > $TEMP_PATH/acctfolders.txt
#cat $TEMP_PATH/acctfolders.txt
grep -e " $P1" $TEMP_PATH/acctfolders.txt > /dev/null
if [ $? -eq 0 ];then
 printf "%s\n" " ** folders for Accounting/$P2 already defined - exiting."
 popd > /dev/null
 exit 0
fi
#printf "see *t/acctfolders.txt for Accounting subfolders."
#exit 0
mkdir $P1
cd ~/Accounting/$curr_yr
$projpath/Listdirs.sh | sed '/complete./d' | gawk '{print }' > $TEMP_PATH/yearfolders.txt
gawk '{print $2}' $TEMP_PATH/yearfolders.txt > $TEMP_PATH/newfolders.txt
# loop on newfolders.txt, creating folders
if test -s $TEMP_PATH/newfolders.txt;then
 cd ~/Accounting/$P1
 file=$TEMP_PATH/newfolders.txt
 while read -e;do
  if [[ $REPLY =~ ^[0-9].* ]];then
   printf "%s\n" "  skipping $REPLY.."
  else
   printf "%s\n" "  creating $P1/$REPLY.."
   mkdir $REPLY
  fi	# end numeric subfolder test
 done < $file
else
 printf "%s\n" " ** no folders from current year to copy.. - exiting."
 popd > /dev/null
 exit 0
fi	# have folders list
popd > /dev/null
#endprocbody
printf "%s\n" "  InitYear complete."
~/sysprocs/LOGMSG "  InitYear $P1  complete."
# end InitYear.sh
