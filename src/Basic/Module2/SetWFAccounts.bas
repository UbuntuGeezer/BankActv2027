'// SetWFAccounts.bas
'//---------------------------------------------------------------
'// SetWFAccounts - Set missing COAs in FB transactions.
'//		3/8/26.	wmk.
'//---------------------------------------------------------------

public sub SetWFAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetWFAccounts(oTransRange)
'//
'// Entry.	User in FB transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/30/25.	wmk.	add "Bank of america" (2047) to lists.
'// 12/13/25.	wmk.	add "Amex epayment (1020) to lists.
'// 7/29/25.	wmk.	add "Sarasota bridge (3040), "American express" (2045),
'// 7/29/25.	 "Citizens" (4090), "Chase credit crd auto" (2043) to lists.
'// 5/10/25.	wmk.	"NIC DOS DIVISION" (SCES) added to matches.
'// 4/21/25.	wmk.	"Interest" added to matches.
'// 4/20/25.	wmk.	"Sarasota bridge ach" added to matches.
'// 11/13/22.	wmk.	*flblue corrected.
'//	11/6/22.	wmk.	original code; adapted from SetFBAccounts.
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
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text

'//	code.
	ON ERROR GOTO ErrorHandler

	'// initialize matching arrays.
	dim nMatchCnt 	As Integer
	nMatchCnt = 24
	dim sMatchStr(nMatchCnt)	As String	'// array of matching strings
	dim nAcctVal(nMatchCnt)		As Integer	'// array of account values
	sMatchStr(0) = "edeposit"				'// 1010
	nAcctVal(0) = 1010
	sMatchStr(1) =  "Fpl"					'// 4040
	nAcctVal(1) = 4040
	sMatchStr(2) =  "1st bankcard"			'// 2041
	nAcctVal(2) = 2041
	sMatchStr(3) =  "co util"				'// 4050
	nAcctVal(3) = 4050
	sMatchStr(4) =  "amazon"				'// 4070
	nAcctVal(4) = 4070
	sMatchStr(5) =  "ballards"				'// 4055
	nAcctVal(5) = 4055
	sMatchStr(6) = "prime video"			'// 4070
	nAcctVal(6) = 4070
	sMatchStr(7) =  "Ssa"					'// 3010
	nAcctVal(7) =  3010
	sMatchStr(8) =  "mortgage"				'// 2100
	nAcctVal(8) =  2100
	sMatchStr(9) =  "gulfmed"				'// 4056
	nAcctVal(9) =  4056
	sMatchStr(10) =  "flblue"				'// 4090
	nAcctVal(10) =  4090
	sMatchStr(11) =  "cash deposit"			'// 1010
	nAcctVal(11) =  1010
	sMatchStr(12) =  "greensky"				'// 2010
	nAcctVal(12) =  2010
	sMatchStr(13) =  "credit crd epay"		'// 2043
	nAcctVal(13) =  2043
	sMatchStr(14) = "Paypal"				'// 1040
	nAcctVal(14) =  1040
	sMatchStr(15) = "Interest payment"		'// 3300
	nAcctVal(15) =  3300
	sMatchStr(16) = "Sarasot bridge ach"	'// 3040
	nAcctVal(16) =  3040
	sMatchStr(17) = "Interest"				'// 3080
	nAcctVal(17) =  3080
	sMatchStr(17) = "NIC DOS DIVISION"		'// 4050 (SCES)
	nAcctVal(17) =  4050
	sMatchStr(18) = "Sarasota bridge"		'// 3040
	nAcctVal(18) =  3040
	sMatchStr(19) = "American express"		'// 2045
	nAcctVal(19) =  2045
	sMatchStr(20) = "Citizens"				'// 4090
	nAcctVal(20) =  4090
	sMatchStr(21) = "Chase credit crd auto"	'// 2043
	nAcctVal(21) =  2043
	sMatchStr(22) = "Amex epayment"			'// 1020
	nAcctVal(22) =  1020
	sMatchStr(23) = "Bank of america"		'// 2047
	nAcctVal(23) =  1020
	sMatchStr(24) = "service fee"			'// 4300
	nAcctVal(24) =	4300

	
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

		'// check for empty account and try to set it.
		if len(oCellAcct.String) = 0 then
		  sRef = oCellRef.String
		  oCellDesc = oSheet.getCellByPosition(COLDESC, li)
		  sDesc = oCellDesc.String
		  nMatch = -1
          
          for ix = 0 to nMatchCnt
           if instr(sDesc,sMatchStr(ix)) > 0 then
             nMatch = ix
             exit for
           endif
          next ix

		  if nMatch >= 0 then
		  	oCellAcct.SetValue(nAcctVal(nMatch))
		  endif          
		endif
	
	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetWFAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetWFAccounts	3/8/26.
'/**/
