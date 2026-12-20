'// SetFBAccounts.bas
'//---------------------------------------------------------------
'// SetFBAccounts - Set missing COAs in FB transactions.
'//		11/20/22.	wmk.	11:36
'//---------------------------------------------------------------

public sub SetFBAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetFBAccounts(oTransRange)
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
'//	10/26/22.	wmk.	original code.
'// 11/20/22.	wmk.	unmatched or empty reference fields mapped to
'//				 account 2040 (Accounts Payable).	
'//
'//	Notes. The "reference" field for each transaction has a
'// text description from the download. Known descriptions are:
'//		Automotive, Everyday Spending, Merchandise, Other, Restaurants,
'//		Travel, Uncategorized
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
		  select case sRef
		  case "Automotive"
			oCellAcct.SetValue(4030)
		  case "Everyday Spending"
		  	'// 7-eleven, Shell, Aldi 4000, Pubix 4000, Wal-mart 4055, Love s 4030, Exxonmobil 4030
		  	'// Chevron 4030, Sunoco 4030
		  	if (instr(sDesc,"7-eleven") + instr(sDesc,"Shell")_
		  	 + instr(sDesc,"Exxon") + instr(sDesc,"Chevron")_
		  	 + instr(sDesc,"Sunoco") + instr(sDesc,"Love s")) > 0 then
		  	  oCellAcct.SetValue(4030)
		  	endif
		  	if instr(1,oCellDesc.String,"Aldi") + instr(1,oCellDesc.String,"Publix") > 0 then
		  	  oCellAcct.SetValue(4000)
		  	endif
		  	if instr(1,oCellDesc.String,"Wal-mart") > 0 then
		  	  oCellAcct.SetValue(4055)
		  	endif
		  case "Merchandise"
		    '// desc = Lowes 4052
		    if instr(1,oCellDesc.String,"Lowes") > 0 then
			  oCellAcct.SetValue(4052)
		    endif
		  case "Other"
		    '// desc = Zoom 4070
		    if instr(1,oCellDesc.String,"Zoom") > 0 then
			  oCellAcct.SetValue(4070)
		    endif
		  case "Restaurants"
		    oCellAcct.SetValue(4012)
		  case "Travel"
		  	'// desc= Greyhound 4800, Southwes 4600, Sunctryair 4600. [hotel] 4700
		  	if instr(1,oCellDesc.String,"Southwe")_
		  	 + instr(1,oCellDesc.String,"Sunctryair") > 0 then
			  oCellAcct.SetValue(4600)
		  	elseif instr(1,oCellDesc.String,"Greyhound") >  0 then
			  oCellAcct.SetValue(4800)
			else
			  oCellAcct.SetValue(4700)
		  	endif
		  case "Uncategorized"
		    '// desc= payment 1020
		    if instr(1,oCellDesc.String,"payment") > 0 then
			  oCellAcct.SetValue(1020)
		    endif
		  case else
		  	  oCellAcct.SetValue(2040)		'// Accounts Payable
		  end select
		endif
	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetFBAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetFBAccounts	11/20/22.
'/**/
