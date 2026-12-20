#!/bin/bash
# SortLineRange.sh - Sort range of lines in file by date field.
#	4/20/25.	wmk.
#
# Usage. bash  SortLineRange.sh <filespec> <line1> <linen> [<type>]
#
#	<filespec> = full path to file to sort lines in
#	<line1> = first line to sort
#	<linen> = last line to sort
#	<type> = (optional) type of file {sh|sql|bas|md}
#		default = sh (shell) (# at beginning of lines)
#		sql = SQL query format (-- * at beginning of lines)
#		bas = Basic format ('// at beginning of lines)
#		md = markdown format (date immediately at beginning of lines)
#
# Exit.	<filespec> lines line1..linen rearranged in reverse chonological order.
#
# Entry. 
#
# Dependencies.
#
# Modification History.
# ---------------------
# 4/20/25.	wmk.	*codebase references replaced with *procsbase so may be run
# 4/20/25.	 from any subsystem (e.g. Accounting).	
# 5/22/24.	wmk.	md support activated.
# 5/10/24.	wmk.	sh|sql|bas|md <type> support.
# 5/9/24.	wmk.	original.
#
# Notes. 
#
# P1=<filespec>, P2=<line1>, P3=<linen>, [P4=<type>]
#
P1=$1
# extract file extension for error mitigation.
flen=${#P1}
fxstrt=$((flen-3))
fext=${P1:fxstrt:3}
P2=$2
P3=$3
P4=${4,,}
if [ -z "$P1" ] || [ -z "$P2" ] || [ -z "$P3" ];then
 echo "SortLineRange <filespec> <line1> <linen> [sh|sql|bas|md] missing parameter(s) - abandoned."
 exit 1
fi
if [ -z "$P4" ];then
 P4=sh
else
 if [ "$P4" != "sh" ] && [ "$P4" != "sql" ] && [ "$P4" != "bas" ] && [ "$P4" != "md" ];then
  echo "SortLineRange <filespec> <line1> <linen> [sh|sql|bas|md] unrecognized sh..md parameter - abandoned."
  exit 1
 fi
fi
# check P4 and prompt user if possible mismatch.
case "$fext" in
".sh")
  if [ "$P4" != "sh" ];then
   echo " fext = '$fext'"
   echo "$fext filename extension does not match '$P4'.."
   read -p " Continue with '$P4' type line sorting (y/n): "
   yn=${REPLY,,}
   if [ "$yn" == "y" ];then
    echo "  proceeding with '$P4' type line sorting"
   else
    echo "SortLineRange exiting due to incompatible sort selection."
    exit 1
   fi
  fi	# != sh
 ;;
".md")
  if [ "$P4" != "md" ];then
   echo " fext = '$fext'"
   echo "$fext filename extension does not match $P4.."
   read -p " Continue with $P4 type line sorting (y/n): "
   yn=${REPLY,,}
   if [ "$yn" == "y" ];then
    echo "  proceeding with '$P4' type line sorting"
   else
    echo "SortLineRange exiting due to incompatible sort selection."
    exit 1
   fi
  fi	# != md
 ;;
 "sql" | "psq")
  if [ "$P4" != "sql" ];then
   echo " fext = '$fext'"
   echo ".sql/psq filename extension does not match '$P4'.."
   read -p " Continue with '$P4' type line sorting (y/n): "
   yn=${REPLY,,}
   if [ "$yn" == "y" ];then
    echo "  proceeding with '$P4' type line sorting"
   else
    echo "SortLineRange exiting due to incompatible sort selection."
    exit 1
   fi
  fi	# != sql
 ;;
#===================== bas ===================================
 "bas")
  if [ "$P4" != "bas" ];then
   echo " fext = '$fext'"
   echo ".bas filename extension does not match '$P4'.."
   read -p " Continue with '$P4' type line sorting (y/n): "
   yn=${REPLY,,}
   if [ "$yn" == "y" ];then
    echo "  proceeding with '$P4' type line sorting"
   else
    echo "SortLineRange exiting due to incompatible sort selection."
    exit 1
   fi
  fi	# != .bas
 ;;
 *)
  echo " fext = '$fext'"
  echo "no recognizable filename extension.."
  read -p " Continue with '$P4' type line sorting (y/n): "
  yn=${REPLY,,}
  if [ "$yn" == "y" ];then
   echo "  proceeding with '$P4' type line sorting"
  else
   echo "SortLineRange exiting due to incompatible sort selection."
   exit 1
  fi
 ;;
esac
~/sysprocs/LOGMSG "  SortLineRange - initiated from Terminal"
echo "  SortLineRange - initiated from Terminal"
#	Environment vars:
if [ -z "$TODAY" ];then
 lclp1=$P1
 . ~/sysprocs/SetToday.sh -v
 P1=$lclp1
fi
procsbase=$gitpath/TerrCode86777/FLsara86777cb/Procs-Dev
lentdy1=${#TODAY1}
strttdy=$(($lentdy1-2))
thisyr=${TODAY1:$strttdy:2}
#echo $thisyr
#exit 0
#procbodyhere
case $P4 in
#================== md ================================
 "md")
  # first convert date fields to yymmdd.
  # then sort the lines
  # then convert the date fields back to mm/dd/yy
  insline=$(($P2-1))
  contline=$((P3+1))
  sed -n "$P2,${P3}p" $P1 > $TEMP_PATH/pass1.txt
  echo "pass1.txt follows.."
  cat $TEMP_PATH/pass1.txt
  read -p "press Enter to continue:"
  #exit 0
  gawk -F "." -f $procsbase/awktxtpass1.awk $TEMP_PATH/pass1.txt > $TEMP_PATH/pass2.txt
  sed -i 's?\.\.?\.?g' $TEMP_PATH/pass2.txt
  echo "pass2.txt follows.."
  cat $TEMP_PATH/pass2.txt
  read -p "press Enter to continue:"
  #exit 0
  #mawk '{printf("%s", substr($1,3,2) "/" substr($1,5,2) "/" substr($1,1,2) ".\t" $2 "\t" $3);for(i=4;i<NF;i++){printf("%s"," " $i)};print " "$NF}' $TEMP_PATH/pass2.txt \
  # > $TEMP_PATH/pass3.txt
  gawk -f $procsbase/awkpass2.awk $TEMP_PATH/pass2.txt \
   > $TEMP_PATH/pass3.txt
  echo "pass3.txt follows.."
  cat $TEMP_PATH/pass3.txt
  read -p "press Enter to continue:"
  #exit 0
  gawk -f $procsbase/awktxtpass3.awk $TEMP_PATH/pass3.txt \
   > $TEMP_PATH/pass4.txt
  sed -i "s?^0??g;s?/0?/?g;/\/\/\./d" $TEMP_PATH/pass4.txt
  echo "pass4.txt follows.."
  cat $TEMP_PATH/pass4.txt
  read -p "press Enter to continue:"
  sed "$P2,${P3}d" $P1 | sed "${insline}r /home/vncwmk3/temp/pass4.txt" > $TEMP_PATH/sortedshell.txt
  sed -i "/Modification History./a$TODAY1.\twmk.\t(automated) Modification History sorted." \
     $TEMP_PATH/sortedshell.txt
#  sed -i "/----------/a# $TODAY1.\twmk.\t(automated) Modification History sorted." \
#    $TEMP_PATH/sortedshell.txt\
 ;;
 "sh")
  # first convert date fields to yymmdd.
  # then sort the lines
  # then convert the date fields back to mm/dd/yy
  insline=$(($P2-1))
  contline=$((P3+1))
  sed -n "$P2,${P3}p" $P1 > $TEMP_PATH/pass1.txt
  echo "pass1.txt follows.."
  cat $TEMP_PATH/pass1.txt
  read -p "press Enter to continue:"
  #exit 0
  gawk -F "." -f $procsbase/awkpass1.awk $TEMP_PATH/pass1.txt > $TEMP_PATH/pass2.txt
  sed -i 's?\.\.?\.?g' $TEMP_PATH/pass2.txt
  echo "pass2.txt follows.."
  cat $TEMP_PATH/pass2.txt
  read -p "press Enter to continue:"
  #exit 0
  #mawk '{printf("%s", substr($1,3,2) "/" substr($1,5,2) "/" substr($1,1,2) ".\t" $2 "\t" $3);for(i=4;i<NF;i++){printf("%s"," " $i)};print " "$NF}' $TEMP_PATH/pass2.txt \
  # > $TEMP_PATH/pass3.txt
  gawk -f $procsbase/awkpass2.awk $TEMP_PATH/pass2.txt \
   > $TEMP_PATH/pass3.txt
  echo "pass3.txt follows.."
  cat $TEMP_PATH/pass3.txt
  read -p "press Enter to continue:"
  #exit 0
  gawk -f $procsbase/awkpass3.awk $TEMP_PATH/pass3.txt \
   > $TEMP_PATH/pass4.txt
  sed -i "s?# 0?# ?g;s?/0?/?g;/\/\/\./d" $TEMP_PATH/pass4.txt
  echo "pass4.txt follows.."
  cat $TEMP_PATH/pass4.txt
  read -p "press Enter to continue:"
  sed "$P2,${P3}d" $P1 | sed "${insline}r /home/vncwmk3/temp/pass4.txt" > $TEMP_PATH/sortedshell.txt
  sed -i "1a# $TODAY.\twmk.\t(automated) Modification History sorted." \
     $TEMP_PATH/sortedshell.txt
  sed -i "/----------/a# $TODAY1.\twmk.\t(automated) Modification History sorted." \
    $TEMP_PATH/sortedshell.txt
 ;;
 #================= sql =============================
 "sql")
  #echo "SortLineRange .. sql type stubbed - exiting."
  #exit 1
  insline=$(($P2-1))
  contline=$((P3+1))
  sed  -n "$P2,${P3}p" $P1 > $TEMP_PATH/pass1.txt
  cat $TEMP_PATH/pass1.txt
#  exit 0
  gawk -f $procsbase/awksqpass1.awk $TEMP_PATH/pass1.txt > $TEMP_PATH/pass2.txt
  sed -i 's?\.\.?\.?g' $TEMP_PATH/pass2.txt
  echo "pass2.txt follows.."
  cat $TEMP_PATH/pass2.txt
  read -p "press Enter to continue:"
  #exit 0
   gawk -f $procsbase/awkpass2.awk $TEMP_PATH/pass2.txt \
   > $TEMP_PATH/pass3.txt
  echo "pass3.txt follows.."
  cat $TEMP_PATH/pass3.txt
  read -p "press Enter to continue:"
  #exit 0
  gawk -f $procsbase/awksqpass3.awk $TEMP_PATH/pass3.txt \
   > $TEMP_PATH/pass4.txt
  sed -i "s?* 0?* ?g;s?/0?/?g;/\/\/\./d" $TEMP_PATH/pass4.txt
  echo "pass4.txt follows.."
  cat $TEMP_PATH/pass4.txt
  read -p "press Enter to continue:"
  sed "$P2,${P3}d" $P1 | sed "${insline}r /home/vncwmk3/temp/pass4.txt" > $TEMP_PATH/sortedshell.tx
  sed "s?<start>?$((${insline}+1))?g;s?<end>?${contline}?g" $procsbase/awkfixsql.tx > $procsbase/awkfixsql.txt
  mawk -f $procsbase/awkfixsql.txt $TEMP_PATH/sortedshell.tx > $TEMP_PATH/sortedshell.txt
  sed -i "1a-- * $TODAY.\twmk.\t(automated) Modification History sorted." \
     $TEMP_PATH/sortedshell.tx
  sed -i "/----------/a-- * $TODAY1.\twmk.\t(automated) Modification History sorted." \
    $TEMP_PATH/sortedshell.txt
;;
# ===================== bas ===========================
 "bas")
  #echo "SortLineRange .. 'bas' type stubbed - exiting."
  #exit 1
  # strip '// from line beginnings and treat as text, then add back in.
  insline=$(($P2-1))
  contline=$((P3+1))
  sed  -n "$P2,${P3}p" $P1 > $TEMP_PATH/pass1a.txt
  sed "s?^'//??g" $TEMP_PATH/pass1a.txt > $TEMP_PATH/pass1b.txt
if [ 1 -eq 0 ];then
  mawk '{printf("%s%s%s%s%s%s",substr($1,length($1)-2,2),"/",substr($1,1,index($1,"/")-1),"/",substr($1,index($1,"/")+1+1,2)," ");for(i=2;i<NF;i++){printf("%s%s",$i," ")}print $NF}' $TEMP_PATH/pass1b.txt > $TEMP_PATH/pass1c.txt
fi
  gawk -f $procsbase/awkbaspass1.awk $TEMP_PATH/pass1b.txt > $TEMP_PATH/pass2.txt
  gawk -f $procsbase/awkpass2.awk $TEMP_PATH/pass2.txt \
   > $TEMP_PATH/pass3.txt
  gawk -f $procsbase/awkbaspass3.awk $TEMP_PATH/pass3.txt \
   > $TEMP_PATH/pass4.txt
  sed -i "s?'// 0?'// ?g;s?/0?/?g;/\/\/\./d" $TEMP_PATH/pass4.txt
#  cat $TEMP_PATH/pass4.txt
#  exit 0
  sed "$P2,${P3}d" $P1 | sed "${insline}r /home/vncwmk3/temp/pass4.txt" > $TEMP_PATH/sortedshell.txt
  grep -e "Modification History" $TEMP_PATH/sortedshell.txt > /dev/null
  if [ $? -eq 0 ];then
   sed -i "/Modification History/a'// $TODAY1.\twmk.\t(automated) Modification History sorted." \
    $TEMP_PATH/sortedshell.txt
  else
   sed -i "/Modification history/a'// $TODAY1.\twmk.\t(automated) Modification History sorted." \
    $TEMP_PATH/sortedshell.txt
  fi
  sed -i "1a'// $TODAY.\twmk.\t(automated) Modification History sorted." \
     $TEMP_PATH/sortedshell.txt
 ;;
 "md")
  echo "SortLineRange .. 'md' type stubbed - exiting."
  exit 1
 ;;
 #================= unrecogized type =============================
 *)
  echo "SortLineRange .. sh|sql|bas|md unrecognized type - exiting."
  exit 1
 ;;
esac

cp -pv $TEMP_PATH/sortedshell.txt $P1
#endprocbody
echo "  SortLineRange complete."
~/sysprocs/LOGMSG "  SortLineRange complete."
# end SortLineRange.sh
