#!/bin/bash
echo " ** UnKillMultSQLs.sh out-of-date **";exit 1
# 2023-09-08   wmk.   (automated) ver2.0 path fixes.
# UnKillMultSQLs.sh - UnKill multiple SQL files removing error at start.
#	9/9/23.	wmk.
#
# Usage. bash  UnKillMultSQLs.sh [<path>] [<type>]
#
#	<path> = (optional) path to <Make-name> file; default is *PWD
#	<type> = (optional) type(s) of SQL to UnKill; psq|sql|all
#		psq = .psq files, sql = .sql files, all = both .psq and .sql files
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
# 9/9/23.	wmk.	original code; adapted from UnKillMultMakes.
# Legacy mods.
# 9/2/23.	wmk.	original code; adapted from UnKillMake.
# 9/8/23.	wmk.	path change for FLsara86777.
#
# Notes. This shell "undoes" all KillSQL operations on SQL files in the
# specified <path> by removing the
# '-out-of-date-exiting' and '.exit 1' lines from the beginning of the SQL
# files.
#
P1=$1
P2=${2,,}
if [ -z "$P1" ];then
 echo "UnKillMultMake [<path>] [psq|sql|all] missing parameter(s)"
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
killsql=$PWD
if [ ! -z "$P1" ];then
 killsql=$P1
fi
echo $killsql
unkillsql=0
unkillpsq=0
if [ -z "$P2" ];then
 unkillpsq=1
elif [ "$P2" == "all" ];then
 unkillsql=1
 unkillpsq=1
elif [ "$P2" == "psq" ];then
 unkillpsq=1
elif [ "$P2" == "sql" ];then
 unkillsql=1
else
 echo "UnKillMultMake [<path>] [psq|sql|all] unrecognized $P2 - abandoned."
 read -p "Enter ctrl-c to remain in TerminaL: "
 exit 1
fi 
pushd ./ > /dev/null
if [ "$killsql" != "./" ];then
 cd $killsql
fi
echo $PWD
TEMP_PATH=$HOME/temp
t=$TEMP_PATH
if test -r $t/killedsqls.txt;then rm $t/killedsqls.txt;fi


if [ $unkillpsq -ne 0 ];then
 grep -rle "out-of-date-exiting" --include "*.psq" >> $t/killedsqls.txt
fi
if [ $unkillsql -ne 0 ];then
 grep -rle "out-of-date-exiting" --include "*.sql" >> $t/killedsqls.txt
fi
if ! test -s $t/killedsqls.txt;then
 echo " no out-of-date files found - UnKillMultSQLs.sh exiting."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 0
fi
if [ 1 -eq 0 ];then
 cat $t/killedsqls.txt
 popd > /dev/null
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 0
fi
# loop on TEMP_PATH/killedsqls.txt.
if [ 1 -eq 0 ];then
 cat $t/killedsqls.txt
 read -p "Enter ctrl-c to interrupt :"
 touch $t/killedsqls.txt	# rewind killedmakes.txt
fi
b=$WINGIT_PATH/TerritoriesCB/FLsara86777/Procs-Dev
file=$t/killedsqls.txt
while read -e;do
 fn=$REPLY
 echo "   processing $fn ..."
 if [ "$killsql" != "./" ];then
  $b/UnKillSQL.sh $fn $killsql
 else
  $b/UnKillSQL.sh $fn
 fi
 if [ $? -eq 0 ];then
  echo "UnKillMake $fn successful."
 else
  echo "UnKillMake $fn failed."
 fi
done < $file
# end UnKillMake.sh
