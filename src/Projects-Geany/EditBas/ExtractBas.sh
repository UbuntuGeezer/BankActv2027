#!/bin/bash
# ExtractBas.sh - Extract Personal2026 .bas block from .bas module.
#	1/3/26.	wmk.
#
# Usage. bash  ExtractBas.sh -h|<xbamodule> <basblock>
#
#	-h = only display ExtractBas shell help
#	<xbamodule> = .bas module to exract <basblock> from
#	<basblock> = .bas block within <xbamodule> to extract
#
# Exit. BankActv2026/src/<xbamodule>/<basblock>.bas = extracted .bas macro.
#
# Modification History.
# ---------------------
# 10/23/26. wmk.    modified for Windows 11.
# 1/3/26.	wmk.	updated for 2026.
# 1/1/26.	wmk.	(automated) UnKillShell to reinstate shell.
# 6/1/25.	wmk.	LOGMSG,s added for build tracking.
# 4/20/25.	wmk.	(automated) Modification History sorted.
# 4/20/25.	wmk.	-h option support. 
# 10/21/23.	wmk.	BankActivity path adjustments for GitHub/BankActivity. 
# 8/23/23.	wmk.	ver2.0 mods to use /src as parent folder. 
#
# P1=<xbamodule>, P2=<basblock>
P1=$1
P2=$2
if [ -z "$P1" ] || [ -z "$P2" ];then
 printf "%s\n" "ExtractBas -h|<xbamodule> <basblock> missing parameter(s) - abandoned."
 exit 1
fi
$sp/LOGMSG "  ExtractBas $P1 $P2 - initiated from Terminal"
printf "%s\n" "  ExtractBas - initiated from Terminal"
#procbodyhere
projpath=$codebase/Projects-Geany/EditBas
cd $projpath
$projpath/DoSed.sh   $P2 $P1
make --silent -f $projpath/MakeExtractBas
#make -f $projpath/MakeExtractBas
#endprocbody
printf "%s\n" "  ExtractBas $P1 $P2 complete."
$sp/LOGMSG "  ExtractBas $P1 $P2 complete."
# end ExtractBas.sh
