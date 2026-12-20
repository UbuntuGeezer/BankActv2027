'// fImportChase.bas
'//---------------------------------------------------------------
'// fImportChase - Import Chase banking transactions.
'//		7/3/20.	wmk.	14:45
'//---------------------------------------------------------------

public function fImportChase(pcSheetNameCell As Any, pcTargNameCell As Any) _
		 As Integer

'//	Usage.	iVar = fImportChase(cSheetNameCell, cTargNameCell)
'//
'//			cSheetNameCell = cell name containing Chase import sheet name
'//			cTargNameCell = cell name containing target sheet name
'//
'//	Exit.	iVar = 0 if no error
'//					-1 otherwise
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	7/3/20.		wmk.	original code; adapted from ImportChase; parameters
'//						added so can be called with cells pointing to
'//						source sheet name and target sheet name
'//
'//	Notes.
'// Chase raw download columns
'// Details Date Description Amount Type Balance Ref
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
dim lStartColimn	As Long
dim lEndRow		As Long
dim lEndColumn	As Long
dim iSheetIx	As Integer
dim oRange As new com.sun.star.table.CellRangeAddress
dim oMoveRange As new com.sun.star.table.CellRangeAddress
dim oTarget	As new com.sun.star.table.CellAddress
dim iRetValue As Integer

dim oColumns As Object
dim oDescCol	As Object
dim oDebitCol As Object

dim nRows 		As Integer
dim i			As Integer
dim iBankItemCnt	As Integer	'// bank transaction count
dim iStatus		As Integer		'// general status
dim sSrcSheet	As String		'// source sheet name from cell
dim sTargSheet	As String		'// target sheet name from cell

	'//	code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()
	sSrcSheet = pcSheetNameCell
	sTargSheet = pcTargNameCell
	
	'// copy download sheet to sheet 1
'	oSheets.copyByName("Chase Download 5-19", "Chase Test Download 5-19",1)
	oSheets.copyByName(sSrcSheet, sTargSheet,1)
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

	'// download has headers; advance StartRow by 1
	if iBankItemCnt = 0 then
		GoTo NoItems
	endif
	oRange.StartRow = oRange.StartRow + 1
	lStartRow = oRange.StartRow
	
'// Chase raw download columns
'// Details Date Description Amount Type Balance Ref
'// remove column 0
'// insert column at 2
'// remove columns 4,5
'// insert column at 4
	oImportSheet.Columns.removeByIndex(0,1)
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right
	oImportSheet.Columns.removeByIndex(4,2)	'// remove Type, Balance columns
	oImportSheet.Columns.insertByIndex(4,1)	'// insert column for COA account

	'// set column widths
	oColumns = oImportSheet.getColumns()	
	lCurrRow = lStartRow
	oDebitCol = oColumns.getByIndex(COLDEBIT)
	oDebitCol.Width = 2267
	oDescCol = oColumns.getByIndex(COLDESC)
	oDescCol.Width = 17256

	'// date, transaction, amounts and make double-entries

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

	iRetValue = 0		'// normal return	
	
NormalExit:
	fImportChase = iRetValue
	exit function

ErrorHandler:
	msgBox("Main - unprocessed error.")
	GoTo NormalExit

NoItems:
	iRetValue = -2
	msgBox("ImportChase - no banking transactions.")
	GoTo NormalExit
	
End Function		'// end fImportChase 7/3/20
'/**/
