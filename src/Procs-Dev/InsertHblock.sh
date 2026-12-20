#!/bin/bash
# InsertHBlock.sh - Insert -h code block into shell.
#	9/19/25.	wmk.
#
# Usage. bash  InsertHBlock.sh -h|<shell> [n]
#
#	-h = only display InsertHBlock shell help
#	<shell> = shell file to insert into
#	[n] = (optional) nth P.=$1 statement to insert after
#	   if 0, insert block after first non-# line.
#
# Dependencies. Procs-Dev/hblock.txt is -h shell code.
#
# Exit.	<shell> has hblock.txt inserted after $P<n> statement.
#
# Modification History.
# ---------------------
# 9/19/25.	wmk.	original.
#
# P1=<shell>, [P2=n]
#
P1=$1
P2=$2
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "InsertHBlock - Insert -h code block into shell."
  printf "%s\n" "InsertHBlock.sh -h|<shell> [n]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display InsertHBlock shell help"
  printf "%s\n" "  <shell> = shell file to insert into"
  printf "%s\n" "  [n] = (optional) nth P.=$1 statement to insert after"
  printf "%s\n" ""
  printf "%s\n" "Results: <shell> has hblock.txt inserted after $P<n> statement."
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "InsertHBlock.sh -h|<shell> [n]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P2" ];then
 P2=1
fi
~/sysprocs/LOGMSG "  InsertHBlock - initiated from Terminal"
printf "%s\n" "  InsertHBlock - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
pushd . > /dev/null
if [ $P2 -ne 0 ];then
  sed -i "/^P$P2=/r $codebase/Procs-Dev/hblock.txt" $P1.sh
else
  sed -i "10r$codebase/Procs-Dev/hblock.txt" $P1.sh
fi
sed -i "s?<filename>?$P1?g" $P1.sh
popd > /dev/null
#endprocbody
printf "%s\n" "  InsertHBlock complete."
~/sysprocs/LOGMSG "  InsertHBlock complete."
# end InsertHBlock.sh
