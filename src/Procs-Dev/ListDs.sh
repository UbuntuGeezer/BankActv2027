#!/bin/bash
# ListDs.sh - List 'd directory folders on <path>.
#	7/27/25.	wmk.
#
# Usage. bash  ListDs.sh -h|<month> <day> [-u <mount-name>]|[<path>]
#
#	-h = only display ListDs shell help
#	-u = (optional) use removable device as source
#	<mount-name> = (mandatory with -u) mount name of removable
#	<path> (optional) path to search for directories
#
# Exit. display list of 'd folders on <path>
#
# Modification History.
# ---------------------
# 7/27/25.	wmk.	bug fix awklistxs.txt > awklistds.txt; -h option added.
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 3/16/24.	wmk.	code checked for 4.0.x compatibility.
# 11/19/23.	wmk.	original code; adapted from ListXs.
#
# P1=-u, P2=<mount-name>, P3=<cong-terr>
# P1=-h|<path>
P1=$1
P2=$2
P3=${3^^}
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ListDs - <description>."
  printf "%s\n" "ListDs.sh -h|<month> <day> [-u <mount-name>]|[<path>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ListDs shell help"
  printf "%s\n" "  -u = (optional) use removable device as source"
  printf "%s\n" "  <mount-name> = (mandatory with -u) mount name of removable"
  printf "%s\n" "  <path> (optional) path to search for directories"
  printf "%s\n" ""
  printf "%s\n" "Results: display list of 'd folders on <path>"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "ListDs.sh -h|<month> <day> [-u <mount-name>]|[<path>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then P1=$PWD;fi
isflash=0
if [ ! -z "$P2" ];then P1=${1,,};isflash=1;fi
if [ $isflash -ne 0 ] && [ -z "$P2" ];then
 printf "%s" "ListDs.sh -h|<month> <day> [-u <mount-name>]|[<path>]"
 echo " missing <mount-name> - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
if [ $isflash -ne 0 ];then
 if ! test -d $U_DISK/$P2;then
   echo "** $P2 not mounted - mount $P2..."
   read -p "  then press {enter} or 'q' to quit: "
   yq=${REPLY^^}
   if [ "$yq" == "Q" ];then
    echo "  ListDs abandoned, drive not mounted."
    exit 0
   fi
   if ! test -d $U_DISK/$P2;then
    echo "** $P2 still not mounted - ListDs abandoned."
    read -p "Enter ctrl-c to remain in Terminal: "
    exit 0
   fi
   echo "continuing with $P2 mounted..."
 else
  echo "continuing with $P2 mounted..."
 fi	# isflash
fi	# not flash drive
projpath=$codebase/Procs-Dev
if [ ! -z "$P2" ];then
 cd $U_DISK/$P2
 if [ ! -z "$P3" ];then
  cd $P3
 fi
else
 cd $P1
fi
if test -f $TEMP_PATH/ListDs.txt;then rm $TEMP_PATH/ListDs.txt;fi
if [ $isflash -ne 0 ];then
 if [ ! -z "SYSID" ];then
  ls -Rlh $PWD/$SYSID/*/*.tar > $TEMP_PATH/ListDs.txt
 fi
 ls -Rlh $PWD/*/*.tar >> $TEMP_PATH/ListDs.txt
else
 ls -lh $P1 > $TEMP_PATH/ListDs.txt
fi
mawk -f $projpath/awklistds.txt $TEMP_PATH/ListDs.txt > $TEMP_PATH/longlist.txt
if [ $isflash -ne 0 ];then
 mawk -F "/" '{if($5 != ENVIRON["congterr"])print $5 ".." $NF;print $NF}' $TEMP_PATH/longlist.txt
else
 mawk -F "/" '{print $NF}' $TEMP_PATH/longlist.txt
fi
echo "ListDs $P1 $P2 complete."
#end ListDs.
