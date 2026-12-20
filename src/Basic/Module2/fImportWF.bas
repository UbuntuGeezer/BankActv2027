'// fImportWF.bas
'//---------------------------------------------------------------
'// fImportWF - Import WellsFargo banking transactions.
'//		12/10/26.	wmk.
'//---------------------------------------------------------------

public function fImportWF(pcSheetNameCell As Any, pcTargNameCell As Any) _
					As Integer

'//	Usage.	iVal = fImportWF(cSheetNameCell, cTargNameCell)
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
'// 12/10/26.   wmk.    raw data comment block delimited.
'//	7/5/20.		wmk.	original code; adapted from fImportChase
'//
'//	Notes.
'// Wells Fargo raw download columns
'// Date Amount * Ref Description
'//
'// insert 2 columns at column 1
'// Date [Desc] [Debit] Credit * Ref Description
'// move column 6 (download desc) to column 1 [Desc]
'// remove column * (4); new column 4 [Account]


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

dim oColumns As Object
dim oDescCol	As Object
dim oDebitCol As Object

dim nRows 		As Integer
dim i			As Integer
dim iBankItemCnt	As Integer	'// bank transaction count
dim iStatus		As Integer		'// general status
dim sSrcSheet	As String		'// source sheet name from cell
dim sTargSheet	As String		'// target sheet name from cell
dim iRetValue 	As Integer		'// returned value

	'//	code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()
	sSrcSheet = pcSheetNameCell
	sTargSheet = pcTargNameCell
	
	'// copy download sheet to sheet 1
	oSheets.copyByName(sSrcSheet, sTargSheet,1)
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

	'// set start row
	if iBankItemCnt = 0 then
		GoTo NoItems
	endif
	lStartRow = oRange.StartRow

	'// insert 2 columns at column 1 for [Desc] and [Debit]
	oImportSheet.Columns.insertByIndex(COLDESC,2)	'// move amounts over 2 columns right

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
			iRetValue = iStatus
			GoTo ErrorHandler
		endif

		iStatus = fRectTextM(oRange)	'// fix up transaction fields
		if iStatus < 0 then
			iRetValue = iStatus
			GoTo ErrorHandler
		endif
		
		iStatus = fRectValsM(oRange)	'// fix up values
		if iStatus < 0 then
			iRetValue = iStatus
			GoTo ErrorHandler
		endif
		
		iStatus = fInsRowM(oRange)	'// fix up values
		if iStatus < 0 then
			iRetValue = iStatus
			GoTo ErrorHandler
		endif
	endif		'// end have bank items conditional

	iRetValue = 0	'// normal return
	
NormalExit:
	fImportWF = iRetValue
	exit function

ErrorHandler:
	msgBox("fImportWF - unprocessed error.")
	GoTo NormalExit
			
NoItems:
	iRetValue = -2
	msgBox("fImportWF - no banking transactions.")
	GoTo NormalExit
	
End Function		'// end fImportWF	11/6/22.
'/**/
