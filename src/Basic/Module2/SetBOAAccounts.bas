'// SetBOAAccounts.bas
'//---------------------------------------------------------------
'// SetBOAAccounts - Set missing COAs in BOA transactions.
'//		12/30/25.	wmk.
'//---------------------------------------------------------------

public sub SetBOAAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetSWAccounts(oTransRange)
'//
'// Entry.	User in SW transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/30/25.	wmk.	add Firehouse, Aldi, Bonefish, Loti to lists.
'// 11/18/25.	wmk.	bug fix, remove superfluous oCellAcct.setvalue;
'// 11/13/25.	 add 'Publix, 'Sprouts, 'Exxon to match list.
'//	12/17/25.	wmk.	original; adapted from SetFBAccounts.
'//
'//	Notes. The "description" field for each transaction has a
'// text description from the download. Known descriptions are:
'//		edeposit, Fpl, 1st bankcard,co util, amazon, ballards,
'//		prime video, Ssa, mortgage, gulfmed, fblue, cash deposit,
'//		greensky, credit crd epay
'//

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F
const COLDEBIT = 2
const COLCRED = 3

'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim oCellDebit		As Object		'// current debit cell
dim oCellCredit		As Object		'// current credit cell
dim oTargetCell		As Object		'// cell to set ref in
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text

'//	code.
	ON ERROR GOTO ErrorHandler
'	msgbox( "SetBOAAccounts stubbed needing modification.")
'	exit sub

	'// initialize matching arrays.
const	cnMatchCnt = 10
	dim sMatchStr(cnMatchCnt)	As String	'// array of matching strings
	dim nAcctVal(cnMatchCnt)	As Integer	'// array of account values
	sMatchStr(0) = "mobile payment"		'// 1020
	nAcctVal(0) = 1020
	sMatchStr(1) = "Sarasota co"			'// 4050
	nAcctVal(1) = 4050
	sMatchStr(2) =  "Mcdonalds"			'// 4012
	nAcctVal(2) =  4012
	sMatchStr(3) =  "Bob evans"			'// 4012
	nAcctVal(3) =  4012
	sMatchStr(4) =  "Publix"			'// 4000
	nAcctVal(4) =  4000
	sMatchStr(5) =  "Sprouts"			'// 4000
	nAcctVal(5) =  4000
	sMatchStr(6) =  "Exxon"				'// 4032
	nAcctVal(6) =  4031
	sMatchStr(7) =  "Firehouse"			'// 4012
	nAcctVal(7) =  4012
	sMatchStr(8) =  "Aldi"				'// 4053
	nAcctVal(8) =  4053
	sMatchStr(9) =  "Bonefish"			'// 4012
	nAcctVal(9) =  4012
	sMatchStr(10) =  "Loti"				'// 4010
	nAcctVal(10) =  4010

if( 1=0 )then
	sMatchStr(0) = "lowes"					'// 4052
	nAcctVal(0) = 4052
	sMatchStr(1) =  "o'reilly"				'// 4030
	nAcctVal(1) = 4030
	sMatchStr(2) =  "wal-mart"				'// 4055
	nAcctVal(2) = 4055
	sMatchStr(3) =  "dunkin"				'// 4012
	nAcctVal(3) = 4012
	sMatchStr(4) =  "Burger king"			'// 4012
	nAcctVal(4) = 4012
	sMatchStr(5) =  "skillets"				'// 4012
	nAcctVal(5) = 4012
	sMatchStr(6) = "applebee's"				'// 4012
	nAcctVal(6) = 4012
	sMatchStr(7) =  "bogey's"				'// 4012
	nAcctVal(7) =  4012
	sMatchStr(8) =  "cracker barrel"		'// 4012
	nAcctVal(8) =  4012
	sMatchStr(9) =  "culvers"				'// 4012
	nAcctVal(9) =  4012
	sMatchStr(10) =  "perkins"				'// 4012
	nAcctVal(10) =  4012
	sMatchStr(11) =  "papa john's"			'// 4012
	nAcctVal(11) =  4012
	sMatchStr(13) =  "marcos"				'// 4012
	nAcctVal(13) =  4012
	sMatchStr(14) = "country hound"			'// 4012
	nAcctVal(14) =  4012
	sMatchStr(15) = "dairy queen"			'// 4012
	nAcctVal(15) =  4012
	sMatchStr(16) = "first watch"			'// 4012
	nAcctVal(16) =  4012
	sMatchStr(17) = "thank you - web"		'// 1020
	nAcctVal(17) =  1020
	sMatchStr(18) = "purchase interest"		'// 4200
	nAcctVal(18) =  4200
	sMatchStr(19) = "office depot"			'// 4070
	nAcctVal(19) =  4070
	sMatchStr(20) = "sunoco"				'// 4030
	nAcctVal(20) =  4030
	sMatchStr(21) = "southwest"				'// 4600
	nAcctVal(21) =  4600
	sMatchStr(22) = "greyhound"				'// 4800
	nAcctVal(22) =  4800
	sMatchStr(23) = "usps"					'// 4070
	nAcctVal(23) =  4070
	sMatchStr(24) = "Late fee"				'// 4300
	nAcctVal(24) =  4300
	sMatchStr(25) = "Circle k"				'// 4031
	nAcctVal(25) =  4031
	sMatchStr(26) = "Citizens premium"		'// 4090
	nAcctVal(26) =  4090
	sMatchStr(27) = "Amazon prime"			'// 4070
	nAcctVal(27) =  4070
	sMatchStr(28) = "Wawa"					'// 4031
	nAcctVal(29) = 4050
	sMatchStr(30) = "Allina"				'// 4056
	nAcctVal(30) = 4056
endif	'// end 1==0

	dim nMatch		As Integer
	dim	ix			As Integer
	'// set up sheet object.
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
	  oCellAcct = oSheet.getCellByPosition(COLACCT, li)
	  oCellRef = oSheet.getCellByPosition(COLREF, li)
	  if len(oCellAcct.String) = 0 then
	    sRef = oCellRef.String
	    oCellDesc = oSheet.getCellByPosition(COLDESC, li)
	    sDesc = oCellDesc.String

  	  '// attempt match on description field.
  	  nMatch = -1          
	  for ix = 0 to cnMatchCnt
        if instr(sDesc,sMatchStr(ix)) > 0 then
          nMatch = ix 
        endif

		if nMatch >= 0 then
		  oCellAcct.SetValue(nAcctVal(nMatch))
		endif

      next ix
      
      endif		'// end 0-length account string

	next li		'// next entry row

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetBOAAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetBOAAccounts	12/30/25.
'/**/
