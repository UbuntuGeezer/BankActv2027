'// SetFBAccts2.bas
'//---------------------------------------------------------------
'// SetFBAccts2 - Set missing COAs in FB transactions.
'//		10/24/23.	wmk.	05:24
'//---------------------------------------------------------------

public sub SetFBAccts2(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetFBAccts2(oTransRange)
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
'// 10/24/23.	wmk.	original code; adapted from SetFBAccounts.
'// Legacy mods.
'//	10/26/22.	wmk.	original code.
'// 11/20/22.	wmk.	unmatched or empty reference fields mapped to
'//				 account 2040 (Accounts Payable).	
'//
'//	Notes. A new download format now comes from the FB site that only has
'// 3 columns. There is no "reference" field in these new downloads, so the
'// Description field is used to set the COA. See SetFBAccounts for the old
'// format and method.

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F

'// local predefined arrays.
const nDiners=19	'// max diners index
Dim sDiners(19)		As String	'// array of restaurant names
 sDiners(0) = "BREAKFAST"
 sDiners(1) = "BURGER KING"
 sDiners(2) = "BOGEY'S"
 sDiners(3) = "CAFE"
 sDiners(4) = "CARRABBAS"
 sDiners(5) = "CRACKER BARREL"
 sDiners(6) = "ARBY S"
 sDiners(7) = "Asaro's"
 sDiners(8) = "CULVERS"
 sDiners(9) = "DUNKIN"
 sDiners(10) = "EATERY"
 sDiners(11) = "MCDONALDS"
 sDiners(12) = "PERKINS"
 sDiners(13) = "RESTAU"
 sDiners(14) = "Subway"
 sDiners(15) = "STEAK-N-SHAKE"
 sDiners(16) = "TACO BELL"
 sDiners(17) = "WAFFLE HOUSE"
 sDiners(18) = "YODERS"
 sDiners(19) = "8TH & ROAST"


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
		  oCellDesc = oSheet.getCellByPosition(COLDESC, li)
		  sDesc = oCellDesc.String

if 1 = 0 then
'//----------------------------------------------------------
'// old code using sRef string
		  sRef = oCellRef.String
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
'//-------------end old code-----------------------------------
endif		'// 1=0 conditional

		  '// known "everyday spending" descriptions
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

		  '// known "Merchandise" descriptions
		    '// desc = Lowes 4052
		    if instr(1,oCellDesc.String,"Lowes") > 0 then
			  oCellAcct.SetValue(4052)
		    endif

		  '// known "Other" descriptions
		    '// desc = Zoom 4070
		    if instr(1,oCellDesc.String,"Zoom") > 0 then
			  oCellAcct.SetValue(4070)
		    endif

		  '//known "Travel" descriptions
		  	'// desc= Greyhound 4800, Southwes 4600, Sunctryair 4600. [hotel] 4700
		  	if instr(1,oCellDesc.String,"Southwe")_
		  	 + instr(1,oCellDesc.String,"Sunctryair") > 0 then
			  oCellAcct.SetValue(4600)
		  	elseif instr(1,oCellDesc.String,"Greyhound") >  0 then
			  oCellAcct.SetValue(4800)
		  	endif

		  '// known "Restaurants
			for i = 0 to nDiners
			 if instr(1,oCellDesc.String,sDiners(i)) > 0 then
			  oCellAcct.SetValue(4012)
			 endif
			next i

		  '// desc= payment 1020
		    if instr(1,oCellDesc.String,"payment") > 0 then
			  oCellAcct.SetValue(1020)
		    endif
		endif	'// length(account string) = 0 conditional

	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetFBAccts2 - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetFBAccts2	10/24/23.
'/**/
