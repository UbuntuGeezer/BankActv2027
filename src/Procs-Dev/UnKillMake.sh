#!/bin/bash
# UnKillMake.sh - UnKill Make by removing illegal command at start.
#	1/5/26.	wmk.
#
# Usage. bash  UnKillMake.sh <Make-name> [<Make>]
#
#	<Make-name> = name of Make to kill (with .sh extension if applies)
#	<path> = (optional) path to <Make-name> file; default is *PWD
#
# Entry.  [<path>/]<Make-name> exists
#		 line 2 is .."out-of-date"
#
# Exit.  [<path>/]<Make-name> modified with line 
#			"\$(error out-of-date)" removed
#		 # *TODAY   wmk. line added.
#
# Modification History.
# ---------------------
# 1/5/26.	wmk.	(automated) Accounting path fixes (Lenovo). 
# 1/5/26.	wmk.	(automated) Modification History sorted.
# 10/19/23.	wmk.	Accounting path adjustments. 
# 10/5/23.	wmk.	ver2.0 paths checked. 
# 10/5/23.	wmk.	improve 'pathbase=' changes by allowing 0.n spaces between 
# 10/5/23.	pathbase	and '='. 
# 9/11/23.	wmk.	eliminate ' ' when fixing *codebase.TerritoriesCB; 
# 9/11/23.	 change (pathbase)/include, /Projects-Geany, /Procs-Dev to use
# 9/11/23.	 (codebase); (codepath) -> (codebase); (basepath)/Projects-Geany
# 9/11/23.	 -> (codebase)/Projects-Geany. 
# 9/8/23.	wmk.	(automated) ver2.0 path fixes. 
# 9/8/23.	wmk.	change from MNcrwg44586 to FLsara86777. 
# 9/2/23.	wmk.	original code; adapted from UnKillShell. 
#
# Notes. This Make "undoes" a KillMake operation by removing the
# \$(error out-of-date) line from the beginning of the *make file
# and adjusting the folderbase = Make to match ver2.0.
#
# P1=<make-name>, [P2=<path>]
P1=$1
P2=$2
if [ -z "$P1" ];then
 echo "UnKillMake <Make-name> [<path>] missing parameter(s)"
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
killMake=$PWD
if [ ! -z "$P2" ];then
 killMake=$P2
fi
echo $killMake/$P1
if ! test -s $killMake/$P1;then
 echo " UnKillMake - $P1 is empty or non-existent."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 0
fi
if [ -z "$b" ];then
 export b=$folderbase/Accounting/Procs-Dev
fi
if [ -z "$TODAY" ];then
 lclP1=$P1
 ~/sysprocs/SetToday.sh -v
 P1=$lclP1
fi
printf "%s\n" "s?GitHub/Libraries-Project/FLsara86777?Accounting/2022/Personal/BankActivity?g" \
  > $TEMP_PATH/sedunkillmake.txt
printf "%s\n%s\n" "/.*(error out-of-date.*)/d" "1a# $TODAY   wmk.   \(automated\) ver2.0 Accounting Make fixes." >> $TEMP_PATH/sedunkillmake.txt
if [ "$killMake" == "./" ];then
 sed -i -f $TEMP_PATH/sedunkillmake.txt $killMake$P1
else
 sed -i -f $TEMP_PATH/sedunkillmake.txt $killMake/$P1
fi
if [ $? -eq 0 ];then
 echo "UnKillMake $P1 $P2 successful."
else
 echo "UnKillMake $P1 $P2 failed."
fi
# end UnKillMake.sh
