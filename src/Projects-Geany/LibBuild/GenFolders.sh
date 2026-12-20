#!/bin/bash
# GenFolders.sh - Create and initialize Personal2026/src/Basic folders.
# 1/3/26.	wmk.
#
# Usage. bash  GenFolders.sh
#
# Entry. 
#
# Dependencies. GetBasList.sh (for generating <xbamodule>Bas.txt listing of all
#	.bas macro blocks within each <xbamodule>.xba. This file will be used by
#	EditBas to extract the source for all .bas macros into Basic/Module_x.
#
# Modification History.
# ---------------------
# 1/3/26.	wmk.	modify generated cpyfile to use -u option (update only).
# 1/3/26.	wmk.	original.
#
export pathbase=$SUBSYS_BASE/Accounting/2026/Personal/Personal2026
export codebase=$pathbase
~/sysprocs/LOGMSG "  GenFolders - initiated from Terminal"
#procbodyhere
pushd ./ > /dev/null
# ensure folders Procs-Dev, and Basic/Import, Basic/Release defined for
# Personal2026.
# get list of .xba files (modules) in Personal2026 main folder.
# ensure folder 'Basic' exists.
# define folders under 'Basic' using list of .xba files.
# copy .xba files to their matching folders
# run GetBasList.sh on each module.
cd $codebase
if ! test -d src;then
 mkdir src
else
 printf "%s\n" "Personal2026/src already exists; skipping.."
fi
cd src
if ! test -d Procs-Dev;then
 mkdir Procs-Dev
else
 printf "%s\n" "Personal2026/src/Procs-Dev already exists; skipping.."
fi
if ! test -d Basic;then
 mkdir Basic
else
 printf "%s\n" "Personal2026/src/Basic already exists; skipping.."
fi
cd Basic
if ! test -d Import;then
 mkdir Import
else
 printf "%s\n" "Personal2026/src/Basic/Import already exists; skipping.."
fi
if ! test -d Release;then
 mkdir Release
else
 printf "%s\n" "Personal2026/src/Basic/Release already exists; skipping.."
fi
cd $pathbase
ls *.bas > $TEMP_PATH/XBAList.txt
mawk -F "." '{print $1}' $TEMP_PATH/XBAList.txt > $TEMP_PATH/ModuleList.txt
# loop creating Basic/Modulex folders.
file=$TEMP_PATH/ModuleList.txt
cd Basic
while read -e;do
 if ! test  -d $REPLY;then
  mkdir $REPLY
 else
  echo "  folder Personal2026/src/Basic/$REPLY already exists - skipping.."
 fi
done < $file
# loop initiliazing .xba files.
popd > /dev/null
cd $SUBSYS_BASE/2026/Personal
file=$TEMP_PATH/XBAList.txt
while read -e;do
 fname=$REPLY
 echo "$fname" > fname.txt
 mawk -F "." '{print "cp -puv " $1 ".bas src/Basic/" $1}' fname.txt > cpyfile.sh
 chmod +x cpyfile.sh
 ./cpyfile.sh
done < $file
# loop initalizing <module>Bas.txt files.
projpath=$codebase/src/Projects-Geany/LibBuild
pushd ./ > /dev/null
cd $projpath
file=$TEMP_PATH/ModuleList.txt
while read -e;do
 modname=$REPLY
 ./GetBasList.sh $modname
done < $file
#endprocbody
echo "  GenFolders complete."
~/sysprocs/LOGMSG "  GenFolders complete."
echo ""
echo "*** Now Use EditBas project to perform module code maintenance."
echo "*** Be sure to run GetModuleXBAHdr to extract XML header."
read -p "Enter ctrl-c to remain in Terminal: "
exit 0
# end GenFolders.sh
