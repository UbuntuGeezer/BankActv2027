#!/bin/bash
# UnKillShell.sh - UnKill (Lenovo) shell by removing illegal command at start.
#	7/25/25.	wmk.
#
# Usage. bash  UnKillShell.sh -h|<shell-name> [<path>]
#
#	-h = only display UnKillShell shell help
#	<shell-name> = name of shell to kill (with .sh extension if applies)
#	<path> = (optional) path to <shell-name> file; default is *PWD
#
# Entry.  [<path>/]<shell-name> exists
#		 line 2 is .."out-of-date"
#
# Exit.  [<path>/]<shell-name> modified with line 
#			"ECHO <shell-name> out-of-date" removed
#
# Modification History.
# ---------------------
# 7/25/25.	wmk.	-h option support. 
# 7/25/25.	wmk.	(automated) Accounting path fixes (Lenovo). 
# 7/25/25.	wmk.	(automated) Modification History sorted.
# 6/1/25.	wmk.	insert comment in target Modification History. 
# 10/23/23.	wmk.	adpapted for Accounting (Lenovo). 
# 10/18/23.	wmk.	adapted for Accounting/2022/Personal/BankActivity/src. 
# 10/11/23.	wmk.	revert to *WINGIT_PATH for HP2 system. 
# 10/5/23.	wmk.	HP-Pavilion; change WINGIT_PATH to git_path in shells. 
# 9/10/23.	wmk.	error message corrected; add *TEMP_PATH/scratchfile to 
# 9/10/23.	 changes made.
# 9/8/23.	wmk.	ver2.0 fix; correct ~/GitHub paths. 
# 9/6/23.	wmk.	code checked for FLsara86777; printf,s adjusted. 
# 9/2/23.	wmk.	modified for MNcrwg44586. 
# 9/1/23.	wmk.	original code. 
#
# Notes. This shell restores a shell from execution after being "killed" by
# KillShell. This shell became necessary for dealing with shells resident on
# a Windows-owned drive since even *sudo cannot use *chmod to change the '+-x'
# flag (executable).
#
# P1=-h|<shell-name>, [P2=<path>]
#
P1=$1
P2=$2
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "UnKillShell - UnKill (Lenovo) shell by removing illegal command at start."
  printf "%s\n" "UnKillShell.sh -h|<shell-name> [<path>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display UnKillShell shell help"
  printf "%s\n" "  <shell-name> = name of shell to kill (with .sh extension if applies)"
  printf "%s\n" "  <path> = (optional) path to <shell-name> file; default is *PWD"
  printf "%s\n" ""
  printf "%s\n" "Results: [<path>/]<shell-name> modified with line "
  printf "%s\n" "  "ECHO <shell-name> out-of-date" removed"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "UnKillShell.sh -h|<shell-name> [<path>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s" "UnKillShell.sh -h|<shell-name> [<path>]"
 printf "%s\n" " [<path>] missing parameter(s)"
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
killpath=$PWD
if [ ! -z "$P2" ];then
 killpath=$P2
fi
if [ "$killpath" == "./" ];then
 msgsep=
else
 msgsep=/
fi
echo $killpath$msgsep$P1
if ! test -s $killpath$msgsep$P1;then
 echo " UnKillShell - $P1 is empty or non-existent."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 0
fi
#
printf "%s\n" "/out-of-date.*exit/d" > $TEMP_PATH/sedunkillsh.txt
printf "%s\n" "s?\$folderbase/Accounting?\$folderbase/Accounting?1" >> $TEMP_PATH/sedunkillsh.txt
printf "%s\n" "1a# $TODAY   wmk.   \(automated\) Accounting path fixes \(Lenovo\)." >> $TEMP_PATH/sedunkillsh.txt
# 7/25/25.	wmk.	(automated) Accounting path fixes (Lenovo).
printf "%s\n" "/#* ----------/i# $TODAY1.\twmk.\t\(automated\) Accounting path fixes \(Lenovo\)." \
 >> $TEMP_PATH/sedunkillsh.txt
if [ "$killpath" == "./" ];then
 sed -i -f $TEMP_PATH/sedunkillsh.txt $killpath$P1
else
 sed -i -f $TEMP_PATH/sedunkillsh.txt $killpath/$P1
fi
if [ $? -eq 0 ];then
 echo "UnKillShell $P1 $P2 successful."
else
 echo "UnKillShell $P1 $P2 failed."
fi
# end UnKillShell.sh
