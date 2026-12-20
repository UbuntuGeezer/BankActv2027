'// SetLBAccounts.bas
'//---------------------------------------------------------------
'// SetLBAccounts - Set missing COAs in Liberty Bank transactions.
'//		10/24/26.	wmk.
'//---------------------------------------------------------------

public sub SetLBAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetLBAccounts(oTransRange)
'//
'// Entry.	User in LB transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 10/24/26.   wmk.    Mcdonald's, Popeyes/4012, 'cem/funeral' 2100,
'// 10/24/26.    Dollar-general,'chk order'/4055, 'amimcabl ins','State farm'
'// 20/24/26.    4090, tmobile/4050, 'Florida fresh'/4000, target/4055 added.
'// 10/24/26.    'Ted' in sheetname and exit if not, since this coded for Ted.
'// 9/13/26.	wmk.	Aldi/4000, T-Mobile/4050, Wal-mart/4055,
'// 9/13/26.	 Subway/4012.
'// 6/6/26.		wmk.	original; adapted from SetSWAccounts.
'//
'//	Notes. The "description" field for each transaction has a
'// text description from the download. Known descriptions are:
'//		ssa  treas, Appfolio, bridlewood, 7-Eleven, Wawa, Racetrac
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
	dim nMatchCnt 	As Integer
	nMatchCnt = 45
	dim sMatchStr(nMatchCnt)	As String	'// array of matching strings
	dim nAcctVal(nMatchCnt)	As Integer	'// array of account values
	sMatchStr(0) = "Dollar tree"			'// 4055
	nAcctVal(0) = 4055
	sMatchStr(1) =  "Racetrac"				'// 4012
	nAcctVal(1) = 4012
	sMatchStr(2) =  "Wm supercenter"		'// 4055
	nAcctVal(2) = 4055
	sMatchStr(3) =  "Circlek"				'// 4012
	nAcctVal(3) = 4012
	sMatchStr(4) =  "Burger king"			'// 4012
	nAcctVal(4) = 4012
	sMatchStr(5) =  "Taco bell"				'// 4012
	nAcctVal(5) = 4012
	sMatchStr(6) = "Dollar general"			'// 4055
	nAcctVal(6) = 4055
	sMatchStr(7) =  "Clwf laundry"			'// 4055
	nAcctVal(7) =  4055
	sMatchStr(8) =  "Ssa"					'// 3010
	nAcctVal(8) =  3010
	sMatchStr(9) =  "bridlewood"			'// 4020
	nAcctVal(9) =  4020
	sMatchStr(10) =  "perkins"				'// 4012
	nAcctVal(10) =  4012
	sMatchStr(11) =  "firehouse"			'// 4012
	nAcctVal(11) =  4012
	sMatchStr(12) =  "Mcdonald s"			'// 4012
	nAcctVal(12) =  4012
	sMatchStr(13) =  "Murphy"				'// 4031
	nAcctVal(13) =  4031
	sMatchStr(14) = "Publix"				'// 4000
	nAcctVal(14) =  4000
	sMatchStr(15) = "dairy queen"			'// 4012
	nAcctVal(15) =  4012
	sMatchStr(16) = "Bob s twist"			'// 4012
	nAcctVal(16) =  4012
	sMatchStr(17) = "Huntington"			'// 2110
	nAcctVal(17) =  2110
	sMatchStr(18) = "purchase interest"		'// 4200
	nAcctVal(18) =  4200
	sMatchStr(19) = "office depot"			'// 4070
	nAcctVal(19) =  4070
	sMatchStr(20) = "grand luxury"			'// 4403
	nAcctVal(20) =  4403
	sMatchStr(21) = "Fpl"					'// 4040
	nAcctVal(21) =  4040
	sMatchStr(22) = "Goodwill"				'// 4800
	nAcctVal(22) =  3020
	sMatchStr(23) = "Usps"					'// 4070
	nAcctVal(23) =  4055
	sMatchStr(24) = "Late fee"				'// 4300
	nAcctVal(24) =  4300
	sMatchStr(25) = "Circle k"				'// 4031
	nAcctVal(25) =  4031
	sMatchStr(26) = "Interest paid"			'// 3080
	nAcctVal(26) =  3080
	sMatchStr(27) = "Appfolio"				'// 5000
	nAcctVal(27) =  5000
	sMatchStr(28) = "Wawa"					'// 4012
	nAcctVal(28) =  4012
	sMatchStr(29) = "Bank of america"		'// 2520
	nAcctVal(29) = 2520
	sMatchStr(30) = "Chase"					'// 2521
	nAcctVal(30) = 2521
	sMatchStr(31) = "Automatic payment"		'// 1020
	nAcctVal(31) = 1020
	sMatchStr(32) = "Aldi"					'// 4000
	nAcctVal(32) = 4000
	sMatchStr(33) = "T-mobile"				'// 4050
	nAcctVal(33) = 4050
	sMatchStr(34) = "Wal-mart"				'// 4055
	nAcctVal(34) = 4055
	sMatchStr(35) = "cem/funeral"			'// 2100
	nAcctVal(35) = 2100
	sMatchStr(36) = "Subway"				'// 4012
	nAcctVal(36) = 4012
	sMatchStr(37) = "Mcdonald's"			'// 4012
	nAcctVal(37) = 4012
	sMatchStr(38) = "Popeyes"				'// 4012
	nAcctVal(39) = 4012
	sMatchStr(39) = "Dollar-general"		'// 4055
	nAcctVal(38) = 4055
	sMatchStr(40) = "chk order"				'// 4055
	nAcctVal(40) = 4055
	sMatchStr(41) = "amicabl ins"			'// 4090
	nAcctVal(41) = 4090
	sMatchStr(42) = "State farm"			'// 4090
	nAcctVal(42) = 4090
	sMatchStr(43) = "tmobile"				'// 4050
	nAcctVal(43) = 4050
	sMatchStr(44) = "Florida fresh"			'// 4000
	nAcctVal(44) = 4000
    sMatchStr(45) = "target"			    '// 4055
	nAcctVal(45) = 4055

	dim nMatch		As Integer
	dim	ix			As Integer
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
	msgbox("in SetLBAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetLBAccounts	10/24/26.
'/**/
