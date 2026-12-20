# setlocalenv.sh - set local environment for subproject.
#	6/16/26.	wmk.
#
# Modification History.
# ---------------------
# 6/16/26.	wmk.	original.
#
if [ "$projname" != "BankActv$acct_yr" ];then
 printf "%s\n" "** setlocalenv must be executed in current shell **"
 printf "%s\n" " looking for *projname BankActv$acct_yr.. - exiting."
 read -p "Enter ctrl-c to remain in Terminal:"
 exit 1
fi
export pathbase=$installbase/Accounting/$acct_yr/Personal/BankActv$acct_yr
export codebase=$pathbase/src

