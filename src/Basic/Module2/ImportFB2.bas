'// ImportFB2.bas
'//---------------------------------------------------------------
'// ImportFB2 - Import First Bankcard banking transactions.
'//		12/10/26.	wmk.
'//---------------------------------------------------------------

public sub ImportFB2()

'//	Usage.	macro call or
'//			call ImportFB2()
'//
'//		before running modify CopyByName statement to use correct sheets
'//
'// Entry.	Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	download sheet copied to sheet index 1
'//			negative entries recorded in Credit column (charges)
'//			positive entries recorded in Debit column (payments)
'//			known COA values set in Account column
'//
'// Calls. fFixDateM, fRectTextM, fRectCValsM, fInsFBCredRowM, SetFBAccts2.
'//
'//	Modification history.
'//	---------------------
'// 12/10/26.	wmk.	(automated) Modification History sorted.
'// 12/2/29.	wmk.	mod to get download sheet name from ToDo.E3 
'// 10/24/23.	wmk.	fix debit account to 1020 when payment transaction 
'// 10/24/23.	 (SetFBAccts2); set Account fields based on Description 
'// 10/24/23.	 (SetFBAccts2). 
'// 10/21/23.	wmk.	adapted from ImportWF for importing 3-column data from 
'// 10/21/23.	 First Bankcard downloads. 
'//
'//	Notes.
'// FirstBankcard raw download columns
'// 	Date Amount Description
'//
'// insert 2 columns at column 1 (for description and debit field)
'// Date [Desc] [Debit] Amount Description
'// move column 4 (download desc) to column 1 [Desc]
'// remove column * (4); new column 4 [Account]


'// constants.
const FB2_COLDATE=0			'// FB2 date column
const FB2_COLAMT=1			'// FB2 amount column
'const FB2_COLREF=3			'// FB2 reference column
const FB2_COLDESC=2			'// FB2 transaction desc column
const COLDESC=1				'// Desc column
'const COLDEBIT=3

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
dim sNewSheetName	As String	'// new sheet name

	'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()
	
	'// get sheet name from "ToDo" cell E3
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,2)
	sSheetName = oSheetCell.String
	sNewSheetName = sSheetName & "_2"
	
	'// copy download sheet to sheet 1
	oSheets.copyByName(sSheetName, sNewSheetName,1)
	oImportSheet = oSheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

	'// insert 2 columns at column 1 for [Desc] and [Debit]
	oImportSheet.Columns.insertByIndex(1,2)	'// move amounts over 2 columns right

	'// move column 4 data to column 1
	oMoveRange.StartRow = oRange.StartRow
	oMoveRange.EndRow = oRange.EndRow
	oMoveRange.StartColumn = 4
	oMoveRange.EndColumn = 4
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
'//		iStatus = fRectCValsM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
'//		iStatus = fInsRowM(oRange)	'// fix up values
		iStatus = fInsFBCredRowM(oRange, cnFBChargeCOA)	'// make double-entry
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oMoveRange.EndRow = (2*iBankItemCnt)-1
		SetFBAccts2(oMoveRange)

	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportFB2 - unprocessed error.")
	GoTo NormalExit
			
End Sub		'// end ImportFB2 	12/10/26.
'/**/
