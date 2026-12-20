# folders.sh - function definitions for (Windows) Accounting folders.
#	10/23/26.	wmk.
#
# Modification History.
# ---------------------
# 10/23/26. wmk.    modified for *Windows branch.
# 6/14/26.	wmk.	modified for BankActv2026 folders.
# 6/1/25.	wmk.	sort functions alphabetically; add cdv to change to 
# 6/1/25.	wmk.	(automated) Modification History sorted.
# 6/1/25.	AcctngVersion	folder for version control managment. 
# 1/5/24.	wmk.	cda mod to accept P1 subfolder; cdb mod using *acct_yr. 
# 1/4/24.	wmk.	cdb added to change to Basic folders. 
# 10/23/23.	wmk.	paths for Lenovo/Accounting folders. 
# 9/21/23.	wmk.	ver 2.0.2 merge with HPPavilion2 changes. 
# 9/14/23.	wmk.	"huh" updated; cdpb (change to *pathbase) added. 
# 9/13/23.	wmk.	ver2.0 paths to FLsara86777 for codebase. 
# 9/11/23.	wmk.	cdt, cds accept subfolders 
# 9/4/23.	wmk.	corrections missed by (automated) corrections. 
function cda(){
 P1=$1
 cd $installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/$P1
}
function cdab(){
 cd $installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/src/Projects-Geany/ArchivingBackups
}
function cdb(){
 P1=$1
 cd $installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/src/Basic/$P1
}
function cdbs(){
 cd $installbase/ShellFiles
}
function cdc(){
 P1=$1
 cd $installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/$P1
}
function cdd(){
 echo "cdd stubbed."
}
function cdg(){
 P1=$1
 cd $folderbase/GitHub/$P1
}
function cdj(){
 P1=$1
 cd $installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/src/Projects-Geany/$P1
}
function cdp(){
 cd $installbase/Gnitnuocc/Accounting/2026/Personal/BankActv2026/src/Procs-Dev
}
function cds(){
 echo "cds stubbed."
}
function cdss(){
 echo "cdss stubbed."
}
function cdt(){
 echo "cdt stubbed."
}
function cdts(){
 echo "cdts stubbed."
}
function cdv(){
 printf "%s\n" "cdv stubbed."
}
function huh(){
 echo "BankActv repository folders.sh functions:"
 echo "cda - change to Accounting/2026/BankActv folder."
 echo "cdab - change to Accounting/2026/BankActv../ArchivingBackups project folder."
 echo "cdb - change to Accounting/2026/BankActv/src/Basic folder."
 echo "cdbs - change to ShellFiles base folder."
 echo "cdc - change to Accounting/*P1"
 echo "cdd - stubbed"
 echo "cdg - change to /GitHub folder."
 echo "cdj - change to Accounting/2026/BankActv../Projects-Geany/*P1 project folder."
 echo "cdp - change to Accounting/2026/BankActv../Procs-Dev."
 echo "cds - stubbed."
 echo "cdss - stubbed."
 echo "cdt - stubbed."
 echo "cdts - stubbed."
 echo "cdv - change to Accounting/2026/BankActv version control repository."
 echo "help/huh - list this list to terminal."
}
function help(){
 huh
 }
