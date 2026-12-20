#!/bin/bash
# KillMakesByDate.sh - Kill shell by inserting illegal command at start.
#	1/4/24.	wmk.
#
# Usage. bash  KillMakesByDate.sh <path> <date>
#
#	path = path to shell files; only processes files
#		with '.sh' file extension
#	<date> = (optional) if specified, all shells whose "modified" date
#		precedes this date will be killed "yyyy-mm-dd"
#
# Entry.  <path>/Make* files exist
#
# Exit.  <path>Make files modified with line 
#			"($)(error out-of-date)"
#
# Modification History.
# ---------------------
# 10/19/23.	wmk.	Accounting path updates.
# 1/4/24.	wmk.	manual remove all *folderbase, *codebase, *pathbase
#			 definitions;SetToday -v parameter included to avoid P1 confusion.
# Legacy mods.
# 9/2/23.	wmk.	original code; adapted from KillShell.
# 9/6/23.   wmk.   (automated) ver2.0 path fixes.
# 9/6/23.	wmk.	paths edited for FLsara86777.
# 9/12/23.	wmk.	error message corrected; bug fix where *binpath was pointing
#			 to MNcrwg44586/Procs-Dev; *folderbase, *codebase, *pathbase
#			 guaranteed set.
#
# Notes. This shell is an alternative way of preventing *make* files from
# executing when they have gone out-of-date (usually because of referenced
# paths changing or system file folder restructuring).
# This process arose to further enforce version control when shells attempt
# to execute *make* files.
#
# P1=<path>, P2=<before-date>
P1=$1
P2=$2
if [ -z "$P1" ];then
 echo "KillMakesByDate <path> [<before-date>] missing parameter(s)"
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
if [ -z "$system_log" ]; then
  system_log=$folderbase/ubuntu/SystemLog.txt
  ~/sysprocs/LOGMSG "  KillMakesByDate - initiated from Make"
  echo "  KillMakesByDate - initiated from Make"
else
  ~/sysprocs/LOGMSG "  KillMakesByDate - initiated from Terminal"
  echo "  KillMakesByDate - initiated from Terminal"
fi 
TEMP_PATH=$HOME/temp
killpath=$P1
if [ "$killpath" == "./" ];then
 msgsep=
else
 msgsep=/
fi
# get today's date *TODAY.
if [ -z "$TODAY" ];then
. $codebase/Procs-Dev/SetToday.sh -v
fi
# if P2 unspecified, use today's date.
b4date=$P2
if [ -z "$b4date" ];then
 case $- in
 "*i*")
 echo "  KillMakesByDate <path> [<before-date>] default date is TODAY"
 read -p "   OK to proceed (y/n)? :"
 yn=${REPLY^^}
 if [ "$yn" != "Y" ];then
  echo "KillMakesByDate terminated at user request."
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 fi
 ;;
 *)
 ;;
 esac
 b4date=$TODAY
fi
# create list of Make* files from P1 path.
pushd ./ > /dev/null
binpath=$codebase/Procs-Dev
cd $killpath
ls -lh Make* > $TEMP_PATH/fullmakes.txt
# use mawk to pare list down to files meeting date criteria.
mawk -v testdate=$b4date -f $binpath/awkkilldates.txt $TEMP_PATH/fullmakes.txt\
 > $TEMP_PATH/datedmakes.txt
echo " cat *TEMP_PATH/datedmakes.txt for file list..."
read -p "Enter ctrl-c when testing...: "
# now loop on files meeting date criteria.
if test -s $TEMP_PATH/datedmakes.txt;then
 dfile=$TEMP_PATH/datedmakes.txt
 while read -e;do
  fn=$REPLY
  echo "  processing $killpath$msgsep$fn..."
  $binpath/KillMake.sh $fn $killpath
 done < $dfile
fi		# end non-empty datedlist
popd > /dev/null
# end KillMakesByDate.sh
