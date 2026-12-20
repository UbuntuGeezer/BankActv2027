'// ImportChase.bas
'//---------------------------------------------------------------
'// ImportChase - Import Chase banking transactions.
'//		12/10/26.	wmk.
'//---------------------------------------------------------------

public sub ImportChase()

'//	Usage.	macro call or
'//			call ImportChase()
'//
'// Entry.	user in BankActivity-yyyy.ods spreadsheet.
'//		"ToDo" sheet has pointer to 'Chase Download mm-dd' sheet
'//		'Chase Download mm-dd' sheet contains raw download data from Chase
'//		banking transactions.
'//
'//	Exit. 'Chase Download mm-dd_2' sheet inserted and modfied into double entry
'//		transactions
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/10/26.   wmk.    raw download comments block delimited.
'// 10/27/23.	wmk.	header documentation updated; warning messagebox added.
'//	7/3/20.		wmk.	original code.
'//
'//	Notes.
'// Chase raw download columns
'// Details Date Description Amount Type Balance Ref
'//
'// remove column 0
'// insert column at 2
'// remove columns 4,5
'// insert column at 4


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
msgbox( "** In ImportChase old code. - exiting since sheet names are" & chr(13) & chr(10)_
	& "hardwired into the code... - exiting.")
	GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()
	
	'// copy download sheet to sheet 1
	oSheets.copyByName("Chase Download 5-19", "Chase Test Download 5-19",1)
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

	'// download has headers; advance StartRow by 1
	if iBankItemCnt = 0 then
		GoTo NoItems
	endif
	oRange.StartRow = oRange.StartRow + 1
	lStartRow = oRange.StartRow
	
'// Chase raw columns
'// Details Date Description Amount Type Balance Ref
'// remove column 0
'// insert column at 2
'// remove columns 4,5
'// insert column at 4
	oImportSheet.Columns.removeByIndex(0,1)
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right
	oImportSheet.Columns.removeByIndex(4,2)	'// remove Type, Balance columns
	oImportSheet.Columns.insertByIndex(4,1)	'// insert column for COA account
if true then
GoTo SkippedWF:
endif

	'// insert 2 columns at column 1 for [Desc] and [Debit]
	oImportSheet.Columns.insertByIndex(1,2)	'// move amounts over 2 columns right

	'// move column 6 data to column 1
	oMoveRange.StartRow = oRange.StartRow
	oMoveRange.EndRow = oRange.EndRow
	oMoveRange.StartColumn = 6
	oMoveRange.EndColumn = 6
	oMoveRange.Sheet = 1
	oTarget.Sheet = 1
	oTarget.Row = oRange.StartRow
	oTarget.Column = COLDESC
	oImportSheet.moveRange(oTarget, oMoveRange)

	'// remove column 4; then insert empty column back in
	
	oImportSheet.Columns.removeByIndex(4,1)
	oImportSheet.Columns.insertByIndex(4,1)
SkippedWF:	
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
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("Main - unprocessed error.")
	GoTo NormalExit

NoItems:
	msgBox("ImportChase - no banking transactions.")
	GoTo NormalExit
	
End Sub		'// end ImportChase     12/10/26.
'/**/
