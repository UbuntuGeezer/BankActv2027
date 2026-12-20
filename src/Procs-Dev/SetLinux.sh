#!/bin/bash
# SetLinux - set *isLinux enironment var for current session.
#	7/25/25.	wmk.
#
# Usage. bash  SetLinux.sh [-h]
#
#	-h = only display SetLinux shell help
#
# Exit. *isLinux environment var = 1 if GNU/Linux system, 0 otherwise.
#
# Modification History.
# ---------------------
# 7/25/25.	wmk.	-h option added; detect chromeos as Linux.
# 7/25/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 5/17/23.	wmk.	original.
#
# Notes. SetLinux must be executed in the current *bash shell:
#	e.g. . Procs-Dev/SetLinux.sh
#
# [P1=-h]
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "SetLinux - set *isLinux enironment var for current session."
  printf "%s\n" ". /SetLinux.sh [-h]"
  printf "%s\n" "  must be run in present shell"
  printf "%s\n" ""
  printf "%s\n" "  -h = (optional) only display SetLinux shell help"
  printf "%s\n" ""
  printf "%s\n" "Results: *isLinux environment var = 1 if GNU/Linux system, 0 otherwise."
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "SetLinux.sh [-h]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
echo $(version) | mawk \
 'BEGIN{isLinux=0}END{print "export isLinux="isLinux}{if($0 ~ /.*Linux.*/ || $0 ~ /chromeos.*/)isLinux=1 }' > $TEMP_PATH/SetLinux.sh
chmod +x $TEMP_PATH/SetLinux.sh
. $TEMP_PATH/SetLinux.sh
# end SetLinux.sh
