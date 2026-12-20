'// ImportWF2.bas
'//---------------------------------------------------------------
'// ImportWF2 - Import WellsFargo banking transactions.
'//		12/10/26.	wmk.
'//---------------------------------------------------------------

public sub ImportWF2()

'//	Usage.	macro call or
'//			call ImportWF2()
'//
'// Entry.	user in BankActivity-yyyy.ods spreadsheet.
'//		"ToDo" sheet has pointer to 'Chase Download mm-dd' sheet
'//		'Chase Download mm-dd' sheet contains raw download data from Chase
'//		banking transactions.
'//
'//	Exit. 'WFDownload mm-dd_2' sheet inserted and modfied into double entry
'//		transactions
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/10/26.   wmk.    download columns comments ended with '//.
'// 5/9/26.     wmk.	original; adapted from ImportChase.
'//
'//	Notes.
'// WF raw download columns
'// Date Description Amount Type Balance Ref
'//
'// insert column at 2
'// insert column at 4
'//

'// constants.
const WF_COLDATE=0			'// WF date column
const WF_COLAMT=2			'// WF amount column
const WF_COLREF=3			'// WF reference column
const WF_COLDESC=4			'// WF transaction desc column
const COLDESC=1				'// Desc column
const COLDEBIT=3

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

	'// download has headers; advance StartRow by 1
	if iBankItemCnt = 0 then
		GoTo NoItems
	endif
	oRange.StartRow = oRange.StartRow
	lStartRow = oRange.StartRow
	
'// raw data expected.
'// Date Description Amount Type Balance Ref
'// insert column at 2
'// insert column at 4
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right
	oImportSheet.Columns.insertByIndex(4,1)	'// insert column for COA account

	oColumns = oImportSheet.getColumns()	
	lCurrRow = lStartRow
	oDebitCol = oColumns.getByIndex(COLDEBIT)
	oDebitCol.Width = 2267
	oDescCol = oColumns.getByIndex(1)
	oDescCol.Width = 17256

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
		
		iStatus = fInsRowM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
	endif		'// end have bank items conditional

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oMoveRange.EndRow = (2*iBankItemCnt)-1
		SetWFAccounts(oRange)

NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportWF2 - unprocessed error.")
	GoTo NormalExit

NoItems:
	msgBox("ImportWF2 - no banking transactions.")
	GoTo NormalExit
			
End Sub		'// end ImportWF2 	5/9/26.
'/**/
