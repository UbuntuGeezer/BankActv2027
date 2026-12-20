#!/bin/bash
# ListSince.sh - List .tar files where date >= P1/P2.
#	3/5/26.	wmk.
#
# Usage. bash  ListSince.sh [ -h] --path <path> --mount-name <mount-name> --year <year> 
#					-- <month> <day> <path>
#
#	-h = only display ListSince shell help
#	--path <path> = file path for files to check
#	--mount-name <mount-name> = flash drive mount name
#		default = (none)
#	--year <yr> = (optional) 2-digit year
#		default = current year
#	<month> = two-digit month
#	<day> = two-digit day of month
#	[<path>] = (mandatory if no --path specified) file path for files to check
#
# Exit. files modified since <mm> <dd> are listed.
#
# Modification History.
# ---------------------
# 3/5/26.	wmk.	'unrecongized corrected to 'unrecognized in message.
# 1/9/26.	wmk.	bug fixes, *projpath to point to Accounting/Procs-Dev, *P5
# 1/9/26.	 default corrected.
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 4/11/25.	wmk.	make *projpath absolute so shell can be used by other
# 4/11/25.	 subsystems.
# 2/18/25.	wmk.	bug fix, order-dependent yr correctly assigned to P5; --year
# 2/18/25.	 documentation clarified to 2-digit year.
# 2/2/25.	wmk.	keyword parameters added.
# 1/11/25.	wmk.	-h option added.
# 1/1/25.	wmk.	major rewrite of parameter handling; keyword parameters
# 1/1/25.	 introduced --path, --mount-name, --year.
# 10/17/24.	wmk.	(automated) Modification History sorted.
# 4/25/24.	wmk.	*TEMP_PATH/longlist cleared before starting. 
# 3/16/24.	wmk.	code checked for 4.0.x compatibility; -v added to SetToday; 
# 3/16/24.	 P1 preserved across SetToday call.
# 11/16/23.	wmk.	code modified to accept <path> or -u <mount-name>; 
# 11/16/23.	wmk.	(automated) Version 3.0.6 Make old paths removed. 
# 11/16/23.	generalized	for Procs-Dev residency; assume 'year is current year. 
# 9/8/23.	wmk.	ver2.0 path update; -u, <mount-name>, [<cong-terr>] 
# 5/26/22.	wmk.	original code. 
#
# P1=-h|<month>, P2=<day>, 
#  P3=(--path <path>|<path>), P4=(--mount-name <mount-name>), P5=(--year <year>)
#
P1=$1
P2=
P3=
P4=
P5=
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ListSince - list files modified since date."
  printf "%s" "ListSince -h|--path <path> --mount-name <mount-name> --year <year>" 
  printf "%s\n" " -- <month> <day> <path> [<yr>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only list ListSince shell help"
  printf "%s\n" "  --path <path> = path to list files from"
  printf "%s\n" "  --mount-name <mount-name> = flash drive to list files from"
  printf "%s\n" "  --year <year> = 2-digit year for since date"
  printf "%s\n" "  <mm> = start month of 'since'"
  printf "%s\n" "  <dd> = start date of 'since'"
  printf "%s\n" "  -u <mount-name> = flash drive source for files"
  printf "%s\n" "  <path> = source path for files"
  printf "%s\n" "  <yr> = (optional) 2-dgit year of 'since'"
  printf "%s\n" "         default - current year"
  printf "%s\n" ""
  exit 0
 else
  if [ "${P1:0:2}" != "--" ];then
   printf "%s" "ListSince -h|--path <path> --mount-name <mount-name> --year <year>" 
   printf "%s" " -- <month> <day> <path> [<yr>]"
   printf "%s\n" " unrecognized option '$P1' - exiting."
   exit 1
  fi
 fi		# have -h
fi	# have -
#=========== general parameter processor ========================================
P1=
odindex=1
inkw=1
args=("$@")
nargs=${#args[@]}
#printf "%s\n" "nargs = '$nargs'"
for (( i=0; i<$nargs; i++ ));do
 if [ $inkw -eq 1 ];then
  #printf "%s\n" "${args[$i]}"
  if [[ ${args[$i]} =~ -- ]];then
   #printf "%s\n" " keyword = '${args[$i]}'"
   if [[ ${args[$i]} =~ .*= ]];then
    #printf "%s\n" " keyword has an equivalenced argument '$value'."
    case ${args[$i]:2:10} in
	 "path")
      value=${args[$i]#*=}
	  P3=$value
	  ;;
	 "mount-name")
      value=${args[$i]#*=}
	  P4=$value
	  ;;
	 "year")
      value=${args[$i]#*=}
	  P5=$value
	  ;;
	 *)
	  printf "%s\n" -n "<filename> [--files=<file-list>|--files <file-list> --suffix <suffx>|--suffix <suffx>.." 
	  printf "%s\n" " - unrecognized '${args[$i]}' - exiting."
	  exit 1
	  ;;
    esac
   elif [ "${args[$i]}" == "--" ];then
    inkw=0
    #printf "%s\n" " switching to order-dependent processing.."
   else	# have keyword with value in next parameter
    j=$((i+1))
    value=${args[$j]}
    #printf "%s\n" " argument value is '$value'."
    case "${args[$i]:2:10}" in
	 "path")
	  P3=$value
	  i=$j
	  ;;
	"mount-name")
	  P4=$value
	  i=$j
	  ;;
	"year")
	  P5=$value
	  i=$j
	  ;;
	 *)
	  printf "%s" "ListSince [--path <path> --mount-name <mount-name> --year <yr>.." 
	  printf "%s\n" " - unrecognized '${args[$i]}' - exiting."
	  exit 1
	  ;;
    esac
    continue
   fi	# equivalenced conditional
  fi
 else # order-dependent processing
#  printf "%s\n" "in order-dependent processing"
#  printf "%s\n" "${args[$i]}"
  case $odindex in
  1)
   P1=${args[$i]}
   ;;
  2)
   P2=${args[$i]}
   ;;
  3)
   P3=${args[$i]}
   ;;
  4)
   P5=${args[$i]}
   ;;
  esac
  odindex=$((odindex+1))
 fi
done
#======================== end general parameter processor ======================
if [ -z "$P5" ];then
 P5=${TODAY:0:4}
fi
yr=$P5
# printf "%s\n" "P1='$P1'   P2='$P2'   P3='$P3'   P4= '$P4'   P5='$P5'"
#P1=$1 set in above order-dependent code
#P2=$2 set in above order-dependent code
#exit 0
if [ -z "$P1" ] || [ -z "$P2" ];then
 printf "%s" "ListSince -h|--path <path> --mount-name <mount-name> --year <year>" 
 printf "%s" " -- <month> <day> <path> [<yr>]"
 printf "%s\n" " missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
if [ -z "$P3" ];then P3=$PWD;fi
isflash=0
if [ ! -z "$P4" ];then isflash=1;fi
# disable until debugged.
if [ 1 -eq 0 ];then
if [ $isflash -ne 0 ] && [ ! -z "$P3" ] && [ -z "$P4" ];then
 echo "ListSince <mm> <dd> [-u <mount-name>]|[<path>] [<yr>] missing <mount-name> - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
if [ $isflash -ne 0 ] && [ ! -z "$P3" ] && [ "$P3" != "-u" ];then
 echo "ListSince <monthname> <day> [-u <mount-name>] [<yr>] bad option $3 - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
fi # end disabled 1=0 code
if [ $isflash -ne 0 ] && ! test -d $U_DISK/$P4;then
   echo "** $P4 not mounted - mount $P4..."
   read -p "  then press {enter} or 'q' to quit: "
   yq=${REPLY^^}
   if [ "$yq" == "Q" ];then
    echo "  ListSince abandoned, drive not mounted."
    exit 0
   fi
   if ! test -d $U_DISK/$P4;then
    echo "** $P4 still not mounted - ListSince abandoned."
    read -p "Enter ctrl-c to remain in Terminal: "
    exit 0
   fi
   echo "continuing with $P4 mounted..."
elif [ $isflash -ne 0 ];then
 echo "continuing with $P4 mounted..."
fi
projpath=$HOME/Accounting/Procs-Dev
pathbase=$P3
sed "s?month?$P1?g;s?dday?$P2?g" $projpath/awkSince.txt > $projpath/awkSinceDirs.txt
if [ $isflash -ne 0 ];then
 if [ ! -z "$P4" ];then
  cd $U_DISK/$P4/$congterr
 else
  cd $pathbase
 fi 
 if test -f $TEMP_PATH/ListSince.txt;then rm $TEMP_PATH/ListSince.txt;fi
 if test -f $TEMP_PATH/longlist.txt;then rm $TEMP_PATH/longlist.txt;fi
 if [ ! -z "SYSID" ];then
  ls -Rlh $PWD/$SYSID/*/*.tar > $TEMP_PATH/ListSince.txt
 fi
 ls -Rlh $PWD/*/*.tar >> $TEMP_PATH/ListSince.txt
else # P3 is path
 ls -lh $P3 > $TEMP_PATH/ListSince.txt
fi
# assume year is current year.
if [ -z "$TODAY" ];then
 lclmonth=$P1
 . $procpath/SetToday.sh -v
 P1=$lclmonth
fi
mawk -v year=$yr -f $projpath/awkSinceDirs.txt $TEMP_PATH/ListSince.txt > $TEMP_PATH/longlist.txt
if [ $isflash -ne 0 ];then
 mawk -F "/" '{if($5 != ENVIRON["congterr"])print $5 ".." $NF;print $NF}' $TEMP_PATH/longlist.txt
else
 mawk -F "/" '{print $NF}' $TEMP_PATH/longlist.txt
fi
echo "ListSince $P1 $P2 complete."
#end ListSince
