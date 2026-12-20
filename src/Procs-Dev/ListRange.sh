#!/bin/bash
# ListRange.sh - List range of lines from file.
#	5/26/24.	wmk.
#
# Usage. bash  ListRange.sh  <filespec> <start-line> [<end-line>]
#
#	<filespec> = file to list from
#	<start-line> = starting line
#	<end-line> = (optional) ending line
#		default = <start-line> + 19
#
# Modification History.
# ---------------------
# 5/26/24.	wmk.	original.
#
# P1=<filespec>, P2=<start-line>, [P3=<end-line>]
#
P1=$1
P2=$2
P3=$3
if [ -z "$P1" ] || [ -z "$P2" ];then
 echo "ListRange <filespec> <start-line> [<end-line>] missing parameter(s) - abandoned."
 exit 1
fi
if [ -z "$P3" ];then
 P3=$(($P2+19))
fi
~/sysprocs/LOGMSG "  ListRange - initiated from Terminal"
echo "  ListRange - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
mawk -v sl=$P2 -v el=$P3 '{if(NR >= sl && NR <= el)print;}' $P1
#endprocbody
echo "  ListRange complete."
~/sysprocs/LOGMSG "  ListRange complete."
# end ListRange.sh
