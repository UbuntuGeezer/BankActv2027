'// SetSWAccounts.bas
'//---------------------------------------------------------------
'// SetSWAccounts - Set missing COAs in FB transactions.
'//		12/13/25.	wmk.
'//---------------------------------------------------------------

public sub SetSWAccounts(poTransRange AS Object)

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
'// 12/13/25.	wmk.	add "Allina" (4056), "Automatic payment" (2020) to lists.
'// 7/29/25.	wmk.	add "Sarasota co" (4050) to match lists
'// 4/21/25.	wmk.	add "Late fee", "Circle k", "Citizens premium", Amazon prime"
'// 4/21/25.	 "Wawa" to lists.
'// 11/11/22.	wmk.	account for misplaced ref field on import.
'//	11/8/22.	wmk.	original code; adapted from SetWFAccounts.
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

	'// initialize matching arrays.
	dim sMatchStr(31)	As String	'// array of matching strings
	dim nAcctVal(31)	As Integer	'// array of account values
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
	sMatchStr(12) =  "mcdonald's"			'// 4012
	nAcctVal(12) =  4012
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
	nAcctVal(28) =  4031
	sMatchStr(29) = "Sarasota co"			'// 4050
	nAcctVal(29) = 4050
	sMatchStr(30) = "Allina"				'// 4056
	nAcctVal(30) = 4056
	sMatchStr(31) = "Automatic payment"		'// 1020
	nAcctVal(31) = 1020

	dim nMatchCnt 	As Integer
	dim nMatch		As Integer
	dim	ix			As Integer
	nMatchCnt = 31
	'// set up sheet object.
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// loop on sheet row data setting empty Ref fields.
	for li = 0 to oRange.EndRow
		oCellRef = oSheet.getCellByPosition(COLREF,li)
		oCellDebit = oSheet.getCellByPosition(COLDEBIT,li)
		oCellCredit = oSheet.getCellByPosition(COLCRED,li)
		
		'// if Ref non-blank and credit field non-empty, set in previous row;
		'//  else if Ref non-blank and credit field non-empty set in next row.
		if oCellRef.String <> "" then	
			sRef = oCellRef.String

			if oCellCredit.String <> "" then		'// set in previous row
				oTargCell = oSheet.getCellByPosition(COLREF, li-1)
			else									'// set in next row
				oTargCell = oSheet.getCellByPosition(COLREF, li+1)
			endif		
			oTargCell.String = sRef
			
		endif	'// have non-empty reference
		
	next li
	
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

dim bHaveMatch	As Boolean
		  bHaveMatch = true
		  
		  '// attempt match on ref field.
		  select case sRef
		   case "Food & Drink"			'// 4012 
		     oCellAcct.SetValue(4012)
		     
		   case "Travel"				'// 4600
		     oCellAcct.SetValue(4600)
		   
		   case "Groceries"				'// 4000
		     oCellAcct.SetValue(4000)
		     
		   case else
		     bHaveMatch = false
		     
		  end select

		 if not bHaveMatch then
		  '// attempt match on description field.          
          for ix = 0 to nMatchCnt
           if instr(sDesc,sMatchStr(ix)) > 0 then
             nMatch = ix
             exit for
           endif
          next ix

		  if nMatch >= 0 then
		  	oCellAcct.SetValue(nAcctVal(nMatch))
		  endif
		 endif		'// not bHaveMatch
		           
		endif	'// empty account string
	
	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetSWAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetSWAccounts	7/29/25.
'/**/
