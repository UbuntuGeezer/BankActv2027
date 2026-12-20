#!/bin/bash
echo " ** UnKillMultMakes.sh out-of-date **";exit 1
# 2023-09-08   wmk.   (automated) ver2.0 path fixes.
# UnKillMakes.sh - UnKill multiple *make files removing error at start.
#	10/11/23.	wmk.
#
# Usage. bash  UnKillMultMakes.sh <path> [-a]
#
#	<path> = path to <Make-name> file; default is *PWD
#	-a = (optional) if specified, do ALL makefiles regardless
#
# Entry.  [<path>/]<Make-name> exists
#		 line 2 is .."(error out-of-date)"
#
# Exit.  [<path>/]<Make-name> modified with line 
#			"\$(error out-of-date)" removed
#		 # *TODAY   wmk. line added.
#
# Modification History.
# ---------------------
# 9/2/23.	wmk.	original code; adapted from UnKillMake.
# 9/8/23.	wmk.	path change for FLsara86777.
# 10/11/23.	wmk.	"UnKillMultMakes" in messages; ellipsis removed from
#			 processing message; -a parameter support, pushd, popd added.
#
# Notes. This Make "undoes" all KillMake operations on *make files in the
# specified <path> by removing the
# \$(error out-of-date) line from the beginning of the *make file
# and adjusting the folderbase = Make to match ver2.0.
#
# P1=<path>, [P2=-a]
P1=$1
P2=${2,,}
if [ -z "$P1" ];then
 echo "UnKillMultMakes <path> [-a] missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
isall=0
if [ ! -z "$P2" ];then
 if [ "$P2" != "-a" ];then
  echo "UnKillMultMakes <path> [-a] unrecognized '$P2' - abandoned."
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 1
 else
  isall=1
 fi
fi
killMake=$PWD
if [ ! -z "$P1" ];then
 killMake=$P1
fi
echo $killMake
#procbodyhere
pushd ./ > /dev/null
if [ "$killmake" != "./" ];then
 cd $killMake
fi
echo $PWD
t=$TEMP_PATH
if [ $isall -eq 0 ];then
 grep -rle "error.*out-of-date" --include "Make*" > $t/killedmakes.txt
 echo "  back from grep..."
 if [ $? -ne 0 ];then
  echo " no out-of-date files found - UnKillMultMakes.sh exiting."
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 fi
 if [ 1 -eq 0 ];then
  cat $t/killedmakes.txt
  popd > /dev/null
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 fi
else
 ls Make* > $t/killedmakes.txt
fi	# end isall
# loop on TEMP_PATH/killedmakes.txt.
if [ 1 -eq 0 ];then
 cat $t/killedmakes.txt
 read -p "Enter ctrl-c to interrupt :"
 touch $t/killedmakes.txt	# rewind killedmakes.txt
fi
b=$WINGIT_PATH/TerritoriesCB/FLsara86777/Procs-Dev
file=$t/killedmakes.txt
while read -e;do
 fn=$REPLY
 echo "   processing $fn .."
 $b/UnKillMake.sh $fn
 if [ $? -eq 0 ];then
  echo "UnKillMake $fn successful."
 else
  echo "UnKillMake $fn failed."
 fi
done < $file
popd > /dev/null
#endprocbody
# end UnKillMake.sh
