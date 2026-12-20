#!/bin/bash
# ListRepoLarge.sh - List large files in repository.
#	12/26/24.	wmk.
#
# Usage. bash  ListRepoLarge.sh
#
# Entry. user inside a git repository tree
#
# Dependencies.
#
# Modification History.
# ---------------------
# 12/26/24.	wmk.	(automated) build level 4.0.12.
# 12/26/24.	wmk.	original.
#
# Notes. 
#
# set parameters P1..Pn here..
#
~/sysprocs/LOGMSG "  ListRepoLarge - initiated from Terminal"
printf "%s\n" "  ListRepoLarge - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclp1
fi
#procbodyhere
git ls-tree -r --long HEAD|sort -k 4 -n -r|less
#endprocbody
printf "%s\n" "  ListRepoLarge complete."
~/sysprocs/LOGMSG "  ListRepoLarge complete."
# end ListRepoLarge.sh
