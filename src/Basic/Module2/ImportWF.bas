'// ImportWF.bas
'//---------------------------------------------------------------
'// ImportWF - Import WellsFargo banking transactions.
'//		12/10/26.	wmk.
'//---------------------------------------------------------------

public sub ImportWF()

'//	Usage.	macro call or
'//			call ImportWF()
'//
'//		before running modify CopyByName statement to use correct sheets
'//
'// Entry.	
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	<exit conditions>
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/10/26.   wmk.    raw data documentation terminated with '//.
'//	7/3/20.		wmk.	original code.
'// 12/2/29.	wmk.	mod to get download sheet name from ToDo.E3
'// 2/10/22.	wmk.	ErrorHandler message corrected.
'// 11/6/22.	wmk.	SetWFAccounts call added.
'//	Notes.
'// Wells Fargo raw download columns
'// Date Description Amount Check# Status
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
dim oSheetCell	As Object		'// sheet name cell
dim sSheetName	As String		'// sheet name to process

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

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oMoveRange.EndRow = (2*iBankItemCnt)-1
		SetWFAccounts(oMoveRange)

	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportWF - unprocessed error.")
	GoTo NormalExit
			
End Sub		'// end ImportWF 	12/10/26.
'/**/
