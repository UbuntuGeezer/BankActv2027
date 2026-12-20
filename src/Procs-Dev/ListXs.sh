#!/bin/bash
# ListXs.sh - List executable files on <path>.
#	7/27/25.	wmk.
#
# Usage. bash  ListXs.sh -h|<path>|-u <mount-name>
#
#	-h = only display ListXs shell help
#	<path> = path to search if not -u
#	-u = (optional) use removable device as source
#	<mount-name> = (mandatory with -u) mount name of removable
#
# Exit.
#
# Modification History.
# ---------------------
# 6/1/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 2/20/25.	wmk.	-h option added.
# 2/20/25.	wmk.	(automated) build level 4.0.13.
# 11/15/23.	wmk.	(automated) Version 3.0.6 Make old paths removed.
# 9/8/23.	wmk.	ver2.0 path update; -u, <mount-name>, [<cong-terr>].
# 3/16/24.	wmk.	code checked for 4.0.x compatibility.
# 5/26/22.	wmk.	original code.
#
# P1=-h
# P1=<path>|-u, P2<mount-name>
P1=$1
P2=$2
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ListXs - List executable files on path."
  printf "%s\n" "ListXs.sh -h|<path>|-u <mount-name>"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ListXs shell help"
  printf "%s\n" "  <path> = path to search"
  printf "%s\n" "  -u <mount-name> = flash drive mount name to search"
  printf "%s\n" ""
  printf "%s\n" "Results: executable files listed from <path>."
  printf "%s\n" ""
  exit 0
 elif [ "$option" != "-u" ];then
  printf "%s" "ListXs.sh -h|<path>|-u <mount-name>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s\n" "ListXs -h|<path>|-u <mount-name> missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
isflash=0
if [ "${P1:0:1}" == "-" ];then P1=${1,,};fi
if [ "$P1" == "-u" ];then
 isflash=1
fi
if [ $isflash -ne 0 ] && [ -z "$P2" ];then
 printf "%s\n" "ListXs -h|<path>|-u <mount-name> missing <mount-name> - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
#
if [ $isflash -ne 0 ] && ! test -d $U_DISK/$P2;then
   printf "%s\n" "** $P2 not mounted - mount $P2..."
   read -p "  then press {enter} or 'q' to quit: "
   yq=${REPLY^^}
   if [ "$yq" == "Q" ];then
    printf "%s\n" "  ListXs abandoned, drive not mounted."
    exit 0
   fi
   if ! test -d $U_DISK/$P2;then
    printf "%s\n" "** $P2 still not mounted - ListXs abandoned."
    read -p "Enter ctrl-c to remain in Terminal: "
    exit 0
   fi
   printf "%s\n" "continuing with $P2 mounted..."
elif [ $isflash -ne 0 ];then
 printf "%s\n" "continuing with $P2 mounted..."
fi
projpath=$codebase/Procs-Dev
if [ ! -z "$P2" ];then
 cd $U_DISK/$P2/$SYSID
else
 cd $P1
fi
if test -f $TEMP_PATH/ListXs.txt;then rm $TEMP_PATH/ListXs.txt;fi
if [ $isflash -ne 0 ];then
 if [ ! -z "SYSID" ];then
  ls -Rlh *.tar > $TEMP_PATH/ListXs.txt
 fi
else
 ls -lh $P3 > $TEMP_PATH/ListXs.txt
fi
mawk -f $projpath/awklistxs.txt -v year=$yr $TEMP_PATH/ListXs.txt > $TEMP_PATH/longlist.txt
cat $TEMP_PATH/longlist.txt
printf "%s\n" "ListXs $P1 $P2 complete."
#end ListXs.
