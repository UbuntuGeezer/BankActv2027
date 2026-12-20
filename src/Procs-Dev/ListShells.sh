#!/bin/bash
# ListShells.sh - List .sh files.
#	7/27/25.	wmk.
#
# Usage. bash  ListShells.sh [-h|<path>|-u] <mount-name>
#
#	-h = only display ListShells shell help
#	<path> = (optional) path to search for .sh files
#	   default = *PWD
#	-u = (optional) use removable device as source
#	<mount-name> = (mandatory with -u) mount name of removable
#
# Exit. .sh shell dates/names displayed
#
# Modification History.
# ---------------------
# 7/27/25.	wmk.	-h option support.
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 11/19/23.	wmk.	original code; adapted from ListXs.
#
# P1=-h|<path>|-u, P2=<mount-name>
#
P1=$1
P2=$2
P3=Accounting
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ListShells - List .sh files."
  printf "%s\n" "ListShells.sh [-h|<path>|-u] <mount-name>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ListShells shell help"
  printf "%s\n" "  <path> = (optional) path to search for .sh files"
  printf "%s\n" "     default = *PWD"
  printf "%s\n" "  -u = (optional) use removable device as source"
  printf "%s\n" "  <mount-name> = (mandatory with -u) mount name of removable"
  printf "%s\n" ""
  printf "%s\n" "Results: .sh shell dates/names displayed"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "ListShells.sh [-h|<path>|-u] <mount-name>"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then P1=$PWD;fi
isflash=0
if [ ! -z "$P2" ];then P1=${1,,};isflash=1;fi
if [ $isflash -ne 0 ] && [ -z "$P2" ];then
 printf "%s" "ListShells.sh [-h|<path>|-u] <mount-name>"
 printf "%s\n" "ListShells missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
#
if [ $isflash -ne 0 ];then
 if ! test -d $U_DISK/$P2;then
   echo "** $P2 not mounted - mount $P2..."
   read -p "  then press {enter} or 'q' to quit: "
   yq=${REPLY^^}
   if [ "$yq" == "Q" ];then
    echo "  ListShells abandoned, drive not mounted."
    exit 0
   fi
   if ! test -d $U_DISK/$P2;then
    echo "** $P2 still not mounted - ListShells abandoned."
    read -p "Enter ctrl-c to remain in Terminal: "
    exit 0
   fi
   echo "continuing with $P2 mounted..."
 else
  echo "continuing with $P2 mounted..."
 fi	# drive mounted
fi	# is flash drive
projpath=$codebase/Procs-Dev
if [ ! -z "$P2" ];then
 cd $U_DISK/$P2
 if [ ! -z "$P3" ];then
  cd $P3
 fi
else
 cd $P1
fi
if test -f $TEMP_PATH/ListShells.txt;then rm $TEMP_PATH/ListShells.txt;fi
if [ $isflash -ne 0 ];then
 ls -lh $P3 > $TEMP_PATH/ListShells.txt
else
 ls -lh $P1 > $TEMP_PATH/ListShells.txt
fi
mawk -f $projpath/awklistshs.txt $TEMP_PATH/ListShells.txt > $TEMP_PATH/longlist.txt
if [ $isflash -ne 0 ];then
 mawk -F "/" '{if($5 != ENVIRON["congterr"])print $5 ".." $NF;print $NF}' $TEMP_PATH/longlist.txt
else
 mawk -F "/" '{print $NF}' $TEMP_PATH/longlist.txt
fi
echo "ListShells $P1 $P2 $P3 complete."
#end ListShells.
