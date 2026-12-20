'// ImportCB.bas
'//---------------------------------------------------------------
'// ImportCB - Import Chase credit "copied" transactions.
'//		7/29/25.	wmk.	08:41
'//---------------------------------------------------------------

public sub ImportCB()

'//	Usage.	macro call or
'//			call ImportCB()
'//
'//
'// Entry.	
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	<exit conditions>
'//
'// Calls. SetSWAccounts.
'//
'//	Modification history.
'//	---------------------
'// 7/29/25.	wmk.	immediate exit with msgbox for ImportCB2.
'// 10/22/22.	wmk.	original code.
'// 12/3/22.	wmk.	documentation clarified for "copied" transactions.	
'//
'//	Notes. This handles SW Airlines Chase Bank card transactions that have been
'//  copied and pasted from the web page.
'// Chase credit raw download columns
'// Date Description Amount
'// THIS IS A CREDIT CARD ACCOUNT, SO THE CHARGES WORK BACKWARDS.
'// Amount is + if charge
'//           - if payment
'//
'// insert column at 2 (moves amount to col 3)
'// insert column at 4 (for COA account)


'// constants.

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

	'//	code.
	ON ERROR GOTO ErrorHandler
	msgbox("ImportCB - Use newer macro ImportCB2..")
	GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()

	'// get sheet name from "ToDo" cell E3
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,2)
	sSheetName = oSheetCell.String
	
	'// copy download sheet to sheet 1
	oSheets.copyByName(sSheetName, sSheetName + "_2",1)
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

	'// insert 1 columns at column 2 for and [Debit]
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right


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
		
		iStatus = fRectCValsM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		iStatus = fInsCrRowM(oRange, cnSWChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
'		SetSWAccounts(oRange)
	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportCB - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportCB	7/29/25.
'/**/
