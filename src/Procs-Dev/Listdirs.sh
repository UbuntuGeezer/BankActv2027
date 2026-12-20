#!/bin/bash
# Listdirs.sh - List subdirectores for <parent-folder>.
#	1/4/26.	wmk.
#
# Usage. bash  Listdirs.sh [-h|<parent-folder>]
#
#	-h = only display Listdirs shell help
#	<parent-folder> = (optional) parent folder to list subdirectories for
#	   default = *PWD
#
# Exit. [./<parent-folder]/subfolders listed
#
# Modification History.
# ---------------------
# 1/4/26.	wmk.	remove .complete message.
# 12/10/25.	wmk.	*projpath updated specific for Accounting; mawk > gawk for
# 12/10/25.	 Windows system compatibility; awklistds qualified with *projpath.
# 7/27/25.	wmk.	-h option support.
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 4/22/24.	wmk.	original code; adapted from ListDs.
#
# P1=-h|<parent-folder>
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "Listdirs - List subdirectores for <parent-folder>."
  printf "%s\n" "Listdirs.sh [-h|<parent-folder>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display Listdirs shell help"
  printf "%s\n" "  <parent-folder> = (optional) parent folder to list subdirectories for"
  printf "%s\n" "     default = *PWD"
  printf "%s\n" ""
  printf "%s\n" "Results: [./<parent-folder]/subfolders listed"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "Listdirs.sh [-h|<parent-folder>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then P1=.;fi
projpath=~/Accounting/Procs-Dev
if test -f $TEMP_PATH/Listall.txt;then rm $TEMP_PATH/Listall.txt;fi
ls -lh $P1 >> $TEMP_PATH/Listall.txt
#mawk '/^d/{print}' $TEMP_PATH/Listall.txt > $TEMP_PATH/Listdirs.txt
#mawk '{print $8}' $TEMP_PATH/Listdirs.txt > $TEMP_PATH/dirlist.txt
gawk -f $projpath/awklistds.txt $TEMP_PATH/Listall.txt > $TEMP_PATH/dirlist.txt
cat $TEMP_PATH/dirlist.txt
#end Listdirs
