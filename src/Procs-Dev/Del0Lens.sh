#!/bin/bash
# Del0Lens.sh - delete 0-length files from folder.
#	7/25/25.	wmk.
#
# Usage.  bash  Del0Lens.sh -h|<folder> [<--dry-run>]
#
#	-h = only display Del0Lens shell help
#	<folder> = folder from which to delete 0-length files.
#	<--dry-run> = [optional] if specified, list 0-length files without removing.
#
# Exit. 0-length files removed (only listed if --dry-run)
#
# Modification History.
# ---------------------
# 7/25/25.	wmk.	-h option support.
# 7/25/25.	wmk.	(automated) Modification History sorted.
# 7/25/25.	wmk.	(automated) Accounting path fixes (Lenovo). 
# 1/25/24.	wmk.	Notes added; *folderbase, *pathbase, *codebase assumed 
# 1/25/24.	 defined on entry.
# 9/22/23.	wmk.	(automated) ver2.0 path fixes.
# 5/11/23.	wmk.	add Updt[1-9][0-9][0-9][MP].csv to known files list. 
# 3/9/23.	wmk.	prompt before deleting "known" files ForceBuild and 
# 3/9/23.	 MissingIDs.csv.
# 2/6/23.	wmk.	bug fix where --dry-run not listing files. 
# 6/25/22.	wmk.	original code. 
#
# Notes. Del0Lens will always ignore filenames: ForceBuild, MissingIDs.csv,
# OBSOLETE, OUTOFDATE, NOMAP, and ~Updt[0-9][0-9][0-9][MP].csv.
#
# P1=-h|<folder>, [P2=--dry-run]
#
P1=$1
P2=$2
# -h option code
if [ "${P1:0:1}" == "-" ];then
 option=${P1,,}
 if [ "$option" == "-h" ];then
  printf "%s\n" "Del0Lens - delete 0-length files from folder."
  printf "%s\n" "Del0Lens.sh -h|<folder> [<--dry-run>]"
  printf "%s\n" ""
  printf "%s\n" "  -h = only display Del0Lens shell help"
  printf "%s\n" "  <folder> = folder from which to delete 0-length files."
  printf "%s\n" "  <--dry-run> = [optional] if specified, list 0-length files without removing."
  printf "%s\n" ""
  printf "%s\n" "Results: 0-length files removed (only listed if --dry-run)"
  printf "%s\n" ""
  exit 0
 else
  printf "%s" "Del0Lens.sh -h|<folder> [<--dry-run>]"
  printf "%s\n" " unrecognized option '$P1' - exiting."
  exit 1
 fi		# have -h
fi	# have -
if [ -z "$P1" ];then
 printf "%s" "Del0Lens.sh -h|<folder> [<--dry-run>]"
 printf "%s\n" " missing parameter(s) - abandoned."
 exit 1
fi
if ! test -d $P1;then
 echo "Del0Lens folder $P1 not found - abandoned."
 exit 1
fi
pushd ./ > /dev/null
cd $P1
ls -lh > $TEMP_PATH/FileList.txt
awk '{ if ( $5 == "0" && substr($1,1,1) != "d" )print $8}' $TEMP_PATH/FileList.txt > $TEMP_PATH/ZeroLens.txt
# now loop deleting ZeroLens files.
dryrun=0
if [ ! -z "$P2" ];then
 echo "dry-run - the following files would be removed:"
 dryrun=1
fi
file=$TEMP_PATH/ZeroLens.txt
re=Updt[1-9][0-9][0-9][MP].csv
while read -e;do
 delflag=1
 echo " $REPLY"
 fname=$REPLY
 if [ "$fname" == "ForceBuild" ] || [ "$fname" == "MissingIDs.csv" ] \
    || [ "$fname" == "OBSOLETE" ] || [ "$fname" == OUTOFDATE ] || [ "$fname" == "NOMAP" ] \
    || [[ $fname =~ $re ]];then
  echo "  skipping $fname..."
  delflag=0
 fi
 if [ -z "$P2" ] && [ $delflag -ne 0 ] && [ $dryrun -eq 0 ];then
  rm -v $fname
 fi
done < $file
popd > /dev/null
echo "Del0Lens complete."
# end Del0Lens
