'// ImportCB2.bas
'//----------------------------------------------------------------
'// ImportCB2 - Import Chase credit "download" (2025) transactions.
'//		12/10/26.	wmk.
'//----------------------------------------------------------------

public sub ImportCB2()

'//	Usage.	macro call or
'//			call ImportCB2()
'//
'//
'// Entry.	
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit. sheet name copied to .._2 sheet name; fields adjusted
'//	 and double entries made; to the extent possible missing COA fields are set
'//
'// Calls. SetSWAccounts.
'//
'//	Modification history.
'//	---------------------
'// 12/10/26.   wmk.    raw block comments delimited.
'// 6/1/25.	    wmk.	original code; adapted from ImportCB1.
'//
'// Notes. This handles SW Airlines Chase Bank card transactions that have been
'//  downloaded from the "activity" web page.
'// (ImportCB fields: Date Description Amount)
'// Chase credit "activity" download columns (revised for 2025)
'// Transaction Date,Post Date,Description,Category,Type,Amount,Memo
'//
'//		category {'Food & Drink', 'Shopping', 'Groceries'...}
'//		type {'Sale', 'Payment', 'Return', 'Fee'..}
'// This is a download account, so the charges work normally.
'// Amount is - if charge
'//           + if payment
'// Transaction date is used, since will match any receipts.
'// Sheet method:
'// (new method CB2) - the new format eliminated the "account" column A
'// start: TransactionDate, PostDate, Description, Category, Type, Amount, Memo
'// remove column B: TransactionDate, Description, Category, Type, Amount, Memo
'// copy column C to column F (overwrite Memo fields):
'//					 TransactionDate, Description, [Category], Type, Amount, Category
'//	remove columns C, D: TransactionDate, Description, Amount, Category
'// insert new column D: TransactionDate, Description, Amount, [COA], Category
'// insert new column C: TransactionDate, Description, [Debit], Amount, COA, Category
'// now have target: Date, Description, <debit>, Amount, COA, Category
'// (old method)
'// source: Date, Description, Amount
'// target: Date, Description, <debit>, Amount, COA
'// insert column at 2 (moves amount to col 3)
'// insert column at 4 (for COA account)

'// constants.
cnCOL_A = 0		'// column indexes
cnCOL_C = 2
cnCOL_D = 3
cnCOL_F = 5

'// local variables.
dim oDoc	As Object	'// component container
dim oSheets As Object	'// sheets collection
dim oImportSheet	As Object	'// imported data sheet
dim lStartRow	As Long
dim lStartColumn	As Long
dim lEndRow		As Long
dim lEndColumn	As Long
dim iSheetIx	As Integer
dim oRange As new com.sun.star.table.CellRangeAddress
dim oMoveRange As new com.sun.star.table.CellRangeAddress
dim oTarget	As new com.sun.star.table.CellAddress

dim oColumns As Object
dim oDescCol	As Object
dim oDebitCol As Object

dim nRows 		As Integer
dim i			As Integer
dim iBankItemCnt	As Integer	'// bank transaction count
dim iStatus		As Integer		'// general status
dim sSheetName	As String		'// current sheet name
dim sNewSheetName	As String	'// new sheet name

	'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
dim oDoc2	AS Object
	oDoc2 = ThisComponent.CurrentController
	oSheets = oDoc.getSheets()

	'// get sheet name from "ToDo" cell E3
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,2)
	sSheetName = oSheetCell.String
	
	'// copy download sheet to sheet 1
	sNewSheetName = sSheetName & "_2"
'	oSheets.copyByName(sSheetName, sSheetName + "_2",1)
	oSheets.copyByName(sSheetName, sNewSheetName,1)
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

if 1 = 0 then
'// old method----------------------------
	'// insert 1 columns at column 2 for and [Debit]
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right
'// end old method-------------------------
endif

if 1 = 0 then
'// old method CB1-------------------------
	'// remove column A (Card).
	oImportSheet.Columns.removeByIndex(cnCOL_A, 1)
'// end old method-------------------------
endif

	'// remove column B (Post date).
	oImportSheet.Columns.removeByIndex(cnCOL_B,1)

	'// copy column C to column F (Category over Memo).
dim lCurrRow	As Integer
dim oCell		As Object
dim oTargCell	As Object

	for i = 0 to iBankItemCnt-1
		lCurrRow = i
		oCell = oImportSheet.getCellByPosition(cnCOL_C,lCurrRow)
		oTargCell = oImportSheet.getCellByPosition(cnCOL_F,lCurrRow)
		oTargCell.String = oCell.String		
	next i

	'// remove columns C, D (Category,Type).
	oImportSheet.Columns.removeByIndex(cnCOL_C,2)

	'// insert new column D (COA).
	oImportSheet.Columns.insertByIndex(cnCOL_D,1)	'// move Category 1 col right

	'// insert new column C (Debit).
	oImportSheet.Columns.insertByIndex(cnCOL_C,1)	'// move amount 1 col right (credit)

	'// Date, Description, [debit], Amount, [COA], Reference.
	'// if have banking items, process date, transaction, amounts	
	if iBankItemCnt > 0 then

		'// fix up date fields
		iStatus = fFixDateM(oRange)		'// fix up date fields
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		iStatus = fRectTextM(oRange)	'// fix up transaction fields
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
'		iStatus = fRectCValsM(oRange)	'// fix up values (+ is charge, - is payment)
		iStatus = fRectValsM(oRange)	'// fix up values (- is charge, + is payment)
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		iStatus = fInsCrRowM(oRange, cnSWChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		'// set column F (Reference) column width.
'		oImportSheet.Columns(cnCOL_F).setwidth(2050)
		MoveToSheet(sNewSheetName)
		SetCBRefWidth()
		
		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
		SetSWAccounts(oRange)
	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportCB2 - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportCB2	12/10/26.
'/**/
