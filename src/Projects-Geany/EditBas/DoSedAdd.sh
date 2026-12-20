#!/bin/bash
# DoSedAdd.sh - Run sed to fix MakeAddLib.tmp > MakeAddLib.
#	6/15/25.	wmk.
#
# Usage. bash DoSedAdd.sh -h|<xbafile> <basname> [<beforebas>]
#
#	-h = only display DoSedAdd shell help
#	<xbafile> = .bas to build
#	<basname> = name of .bas to add (e.g. NewSub)
#	<beforebas> = (optional) name of .bas at which to insert <basname> before
#
# Entry. *libbase/src/Basic/<xbafile/<xbafile>Bas.txt = list of .bas blocks in <xbafile.xba>
#
# Exit.	*libbase/src/Basic/<xbafile>/<xbafile>Bas.txt = new list of .bas blocks
#			for building <xbafile>.xba
#
# Modification History.
# ----------------------
# 6/15/26.	wmk.	(automated) Accounting path fixes (Lenovo).
# 6/1/25.	wmk.	LOGMSG,s added for build tracking.
# 4/20/25.	wmk.	(automated) Modification History sorted.
# 4/20/25.	wmk.	-h option support. 
# 6/25/23.	wmk.	orignal code; adpapted from DoSedBuild. 
# 6/25/23.	wmk.	original code; edited for FLsara86777 library; mod to 
# 6/25/23.	 rebuild <xbafile>Bas.txt to account for new .bas files. 
# 6/20/23.	wmk.	original code; adapted from DoSed for Territories. 
# 9/23/22.	wmk.	(automated) CB *codebase env var support. 
# 4/24/22.	wmk.	*pathbase* env var included. 
# 3/8/22.	wmk.	original code. 
#
# P1=-h|<xbafile>, P2=<basname>, [P3=<beforebas>]
#
P1=$1
P2=$2
P3=$3
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "DoSedAdd - Run sed to fix MakeAddLib.tmp > MakeAddLib."
  printf "%s\n" "DoSedAdd.sh -h|<xbafile> <basname> [<beforebas>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display DoSedAdd shell help"
  printf "%s\n" "  <xbafile> = .bas to build"
  printf "%s\n" "  <basname> = name of .bas to add (e.g. NewSub)"
  printf "%s\n" "  <beforebas> = (optional) name of .bas at which to insert <basname> before"
  printf "%s\n" ""
  printf "%s\n" "Results: *libbase/src/Basic/<xbafile>/<xbafile>Bas.txt = new list of .bas blocks"
  printf "%s\n" "   for building <xbafile>.xba"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "DoSedAdd.sh -h|<xbafile> <basname> [<beforebas>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ] || [ -z "$P2" ];then
 echo "EditBas/DoSedAdd -h|<xbafile> <basname> [<beforebas>] missing parameter(s) - abandoned."
 read -p "Enter ctrl-c to remain in Terminal: "
 exit 1
fi
#procbodyhere
projpath=$libbase/src/Projects-Geany/EditBas
targpath=$libbase/src/Basic/$P1
fsuffx=Bas
sed -n "/^$P2\$/p" $targpath/$P1$fsuffx.txt > $TEMP_PATH/CurrBasList.txt
if test -s $TEMP_PATH/CurrBasList.txt;then
 echo "** block with same name '$P2' already in $P1$suffx - skipping.. "
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
fi
grep -e "$P2" $targpath/$P1$fsuffx.txt > $TEMP_PATH/CurrBasList.txt
if test -s $TEMP_PATH/CurrBasList.txt;then
 echo "** blocks with similar name(s) to '$P2' already in $P1$suffx.. "
 cat $TEMP_PATH/CurrBasList.txt
 read -p "Do you wish to continue (y/n)? "
 yn=${REPLY^^}
 if [ "$yn" != "Y" ];then
  echo "DoSedAdd.sh abandoned at user request."
  read -p "Enter ctrl-c to remain in Terminal: "
  exit 0
 fi
fi
#echo "early termination for testing..."
#read -p "Enter ctrl-c to remain in Terminal: "
#exit 0
#
sed  "s?<xbafile>?$P1?g;s?<basname>?$P2?g;s?<where>?$P3?g" \
 $projpath/MakeAddBas.tmp > $projpath/MakeAddBas
echo "DoSedAdd $P1 $P2 $P3 complete."
$sp/LOGMSG " DoSedAdd $P1 $P2 $P3 complete."
#endprocbody
# end DoSedAdd.sh
