# cdyr - Change to Accounting system year.
#	11/5/22.	wmk.
function cdp(){
 cd ~/Accounting/Procs-Dev
}
function cdyr(){
P1=$1
if [ -z "$P1" ];then
 cd ~/Accounting/2022
else
 cd ~/Accounting/$P1
fi
}
function cdTaxes(){
P1=$1
if [ -z "$P1" ];then
 cd ~/Accounting/2022/Form-1040-wmk
else
 cd ~/Accounting/$P1/Form-1040-wmk
fi
}
function cdPers(){
P1=$1
if [ -z "$P1" ];then
 cd ~/Accounting/2022/Personal
else
 cd ~/Accounting/$P1/Personal
fi
}
function cdBiz(){
P1=$1
if [ -z "$P1" ];then
 cd ~/Accounting/2022/WiKeeComm
else
 cd ~/Accounting/$P1/WiKeeComm
fi
}
listprocs(){
 P1=$1
 if [ -z "$P1" ];then
  grep -e "[a-z](){" ~/Accounting/Procs-Dev/AcctProcs.sh
 else
  grep -e "[a-z](){" $P1
 fi
}

