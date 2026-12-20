#!/bin/bash
# ShowVersions.sh - Show Accounting component versions.
#	7/27/25.	wmk.
#
# Usage. bash  ShowVersions.sh [-h]
#
#	-h = only display ShowVersions shell help
#
# Entry. 
#
# Exit. Curr..Version contents displayed at Terminal.
#
# Modification History.
# ---------------------
# 7/27/25.	wmk.	(automated) Accounting path fixes (Lenovo).
# 6/1/25.	wmk.	original; adapted from Territories.
#
# Notes. ShowVersions exposes the contents of CurrACVersion, CurrBAVersion,
# CurrBKVersion, and CurrTWVersion from the AcctngVersion project.
# The configuration file /.config/Accounting/config.sh has the "running"
# system values. 
#
P1=$1
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "ShowVersions - Show Accounting component versions."
  printf "%s\n" "ShowVersions [-h]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display ShowVersions shell help"
  printf "%s\n" ""
  printf "%s\n" "Results - current build levels of all Accounting components displayed."
  printf "%s\n" ""
  exit 0
 else
  printf "%s\n" "ShowVersions [-h] unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
#procbodyhere
cat $folderbase/Accounting/AcctngVersion/CurrVersion | gawk '{print "CurrVersion = " $1}'
cat $folderbase/Accounting/AcctngVersion/CurrACVersion | gawk '{print "CurrACVersion = " $1}'
cat $folderbase/Accounting/AcctngVersion/CurrBAVersion | gawk '{print "CurrBAVersion = " $1}'
cat $folderbase/Accounting/AcctngVersion/CurrBKVersion | gawk '{print "CurrBKVersion = " $1}'
cat $folderbase/Accounting/AcctngVersion/CurrTWVersion | gawk '{print "CurrTWVersion = " $1}'
ls -lh $folderbase/Accounting/AcctngVersion/Curr??Version > $TEMP_PATH/CurrFiles.txt
gawk '{print $8 "  " $6 " " $7 " "}' $TEMP_PATH/CurrFiles.txt > $TEMP_PATH/pass1.txt
gawk -F "/" '{print $NF}' $TEMP_PATH/pass1.txt
#endprocbody
printf "%s\n" "  ShowVersions complete."
~/sysprocs/LOGMSG "  ShowVersions (AcctngVersion) complete."
# end ShowVersions.sh
