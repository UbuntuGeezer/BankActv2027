'// ImportBOA.bas
'//---------------------------------------------------------------
'// ImportBOA - Import BOA (Allegiant) credittransactions.
'//		12/17/25.	wmk.	11:16
'//---------------------------------------------------------------

public sub ImportBOA()

'//	Usage.	macro call or
'//			call ImportBOA()
'//
'//
'// Entry.	cnBOAChargeCOA constant defined.
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	<sheet>_2 has imported transactions as double entries.
'//
'// Calls. fFixDateM, fRectTextM, fRectValsM, fInsCRRowM, SetBOAAccounts.
'//
'//	Modification history.
'//	---------------------
'// 12/17/25.	wmk.	original.
'//
'//	Notes. This handles SW Airlines Chase Bank card transactions that have been
'//  copied and pasted from the web page.
'// BOA credit raw download columns
'// Date,RefNo,Payee,Address,Amount
'// THIS IS A CREDIT CARD ACCOUNT, SO THE CHARGES WORK AS FOLLOWS:
'// Amount is - if charge
'//           + if payment
'//
'// Method.
'// remove column 3 > Date, RefNo, Payee, Amount
'// remove column 1 > Date, Payee, Amount
'// (old)insert column at 2 (moves amount to col 3)
'// (old)insert column at 4 (for COA account)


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

	oImportSheet.Columns.removeByIndex(3,1)		'// remove column 3
	oImportSheet.Columns.removeByIndex(1,1)		'// remove column 1
	'// insert 1 columns at column 2 for [Debit]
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
		
		iStatus = fRectValsM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		iStatus = fInsCrRowM(oRange, cnBOAChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
		SetBOAAccounts(oRange)

	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportBOA - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportBOA	12/17/25.
'/**/
