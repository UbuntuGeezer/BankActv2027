'// ImportLB.bas
'//---------------------------------------------------------------
'// ImportLB - Import Liberty Bank banking transactions.
'//		12/10/26.	wmk.	00:29
'//---------------------------------------------------------------

public sub ImportLB()

'//	Usage.	macro call or
'//			call ImportChase()
'//
'// Entry.	user in BankActivity-yyyy.ods spreadsheet.
'//			Sheet "ToDo" cell E3 contains download sheet name
'//		'Liberty Download mm-dd' sheet contains raw download data from
'//		Liberty banking transactions.
'//
'//	Exit. 'Liberty Download mm-dd_2' sheet inserted and modfied into double entry
'//		transactions
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/10/26.   wmk.    delimit raw download comments.
'// 6/16/26.	wmk.	fix orange.EndRow before SetLBAccounts.
'//	6/6/26.		wmk.	original code.
'//
'//	Notes.
'// Liberty raw download columns
'// Account# Date Check Description Debit Credit Status Balance
'//
'// insert new column at G(6)
'// copy column C(2) to column H(7)
'// remove column C(2)
'// remove column A(0)


'// constants.
const LB_COLDATE=1			'// LB date column
const LB_COLCHECK=2			'// LB check column
const LB_COLDEBIT=4			'// LB debit column
const LB_COLCREDIT=5			'// LB credit column
const LB_COLSTATUS=6			'// LB status column
const LB_COLBALANCE=7		'// LB balance column
const LB_COLNWDEBIT=2		'// new debit column
const LB_COLNWCREDIT=3		'// new credit column
const LB_COLNWCHECK=7		'// new check column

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

	'// download has headers; advance StartRow by 1
	if iBankItemCnt = 0 then
		GoTo NoItems
	endif
'	oRange.StartRow = oRange.StartRow + 1
	lStartRow = oRange.StartRow
	
'// Liberty raw columns
'// acct# Date Check Description Debit Credit Status Balance
'// insert new column at LB_STATUS(6)
'// copy column LB_CHECK(2) to column H(7)
'// remove column C(2)
'// remove column A(0)
	oImportSheet.Columns.insertByIndex(LB_COLBALANCE,1)	'// move status, bal 1 column right

'// copy column LBCOLCHECK(2) to column LBCOLNWCHECK(7)
    '// copy data from column D to column G.
    '//  TransDate TransPost Description Category Type Amount Category
	for i = 0 to iBankItemCnt-1
		lCurrRow = i
		oCell = oImportSheet.getCellByPosition(LB_COLCHECK,lCurrRow)
		oTargCell = oImportSheet.getCellByPosition(LB_COLNWCHECK,lCurrRow)
		oTargCell.String = oCell.String		
	next i

'// remove orig check, acct# columns.
	oImportSheet.Columns.removeByIndex(2,1)	'// remove orig Check column
	oImportSheet.Columns.removeByIndex(0,1)	'// remove orig acct# column

	oColumns = oImportSheet.getColumns()	
	lCurrRow = lStartRow
	oDebitCol = oColumns.getByIndex(LB_NWDEBIT)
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
		
if (1 = 0 )then
		iStatus = fRectValsM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
endif	'// no need to fix values as already in Debit/Credit columns

		iStatus = fInsRowM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
	endif		'// end have bank items conditional
	
	oRange.EndRow = (2*iBankItemCnt)-1
	SetLBAccounts(oRange)
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportLB - unprocessed error.")
	GoTo NormalExit

NoItems:
	msgBox("ImportLB - no banking transactions.")
	GoTo NormalExit
	
End Sub		'// end ImportLB 6/16/26.
'/**/
