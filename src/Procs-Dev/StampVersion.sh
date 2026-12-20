#!/bin/bash
# StampVersion.sh - Stamp folder with specified version.
#	7/27/25.	wmk.
#
# Usage. bash  StampVersion.sh  -h|<path> mn|ac|ba|bk|tw|<fullversion> [-p]
#
#	-h = only display StampVersion shell help
#	<path> = path to stamp with version file
#	mn|ac|ba|bk|tw|<fullversion> = version type; mn = MAIN and yers, ac = AC_BUILD,
#	 ba = BA_BUILD, bk = BK_BUILD, tw = TW_BUILD.
#	<fullversion> = full version stamp (e.g. CB_BUILD.($)CB_BUILD
#	-p = do not prompt for verification of <fullversion>
#
# Exit. <path>/<version> empty file created.
#
# Modification History.
# ---------------------
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 5/30/25.	wmk.	original; adapted from Territories.
#
# P1=-h|<path>, P2=<version>, [P3=-p]
#
P1=$1
P2=$2
P3=${3,,}
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "StampVersion - Stamp folder with specified version."
  printf "%s\n" "StampVersion.sh  -h|<path> mn|ac|ba|bk|tw|<fullversion> [-p]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display StampVersion shell help"
  printf "%s\n" "  <path> = folder to stamp with version"
  printf "%s\n" "  mn|ac|ba|bk|tw|<fullversion> = version type"
  printf "%s\n" "   mn = MAIN and yers, ac = AC_BUILD,"
  printf "%s\n" "   ba = BA_BUILD, bk = BK_BUILD, tw = TW_BUILD."
  printf "%s\n" "   <fullversion> = full version stamp (e.g. ACCT_BUILD.($)ACCT_BUILD)"
  printf "%s\n" "    -p = do not prompt for verification of <fullversion>"
  printf "%s\n" ""
  printf "%s\n" "Results: <path> has *_BUILD.version empty file added."
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "StampVersion.sh  -h|<path> mn|ac|ba|bk|tw|<fullversion> [-p]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ] || [ -z "$P2" ];then
 printf "%s" "StampVersion.sh  -h|<path> mn|ac|ba|bk|tw|<fullversion> [-p]"
 printf "%s\n"  " missing parameter(s) - abandoned."
 exit 1
fi
if [ ${#P2} -eq 2 ];then
 P2=${2,,}
fi
prompt=1
if [ ! -z "$P3" ];then
 if [ "$P3" == "-p" ];then
  prompt=0
 else
  printf "%s" "StampVersion.sh  -h|<path> mn|ac|ba|bk|tw|<fullversion> [-p]"
  printf "%s\n" "  unrecognized option $P3 - abandoned."
 fi
fi
~/sysprocs/LOGMSG "  StampVersion - initiated from Terminal"
printf "%s\n" "  StampVersion - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclpath=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclpath
fi
#procbodyhere
pushd ./ > /dev/null
cd $P1
case "$P2" in
"mn")
  build=ACCT_BUILD.$ACCT_BUILD
 ;;
"ac")
  build=AC_BUILD.$AC_BUILD
 ;;
"ba")
  build=BA_BUILD.$BA_BUILD
 ;;
"bk")
  build=BK_BUILD.$BK_BUILD
 ;;
"tw")
  build=TW_BUILD.$TW_BUILD
 ;;
*)
 if [ $prompt -ne 0 ];then
  echo "build to stamp is '$P2'.."
  read -p "Enter ctrl-c to cancel: "
 fi
 build=$P2
 ;;
esac

perdpos=$(expr index "$build" ".")
if [ $perdpos -ge 0 ];then
 lstix=$(($perdpos-1))
 bldstr=${build:0:lstix}
else
 bldstr=$build
fi
rm ${bldstr}*
touch $build
popd > /dev/null
#endprocbody
printf "%s\n" "  StampVersion complete."
~/sysprocs/LOGMSG "  StampVersion complete."
# end StampVersion.sh
