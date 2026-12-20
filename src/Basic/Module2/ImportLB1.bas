'// ImportLB1.bas
'//---------------------------------------------------------------
'// ImportLB1 - Import Liberty Bank banking transactions.
'//		12/10/26.	wmk.
'//---------------------------------------------------------------

public sub ImportLB1()

'//	Usage.	macro call or
'//			call ImportLB1()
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
'// 12/10/26.   wmk.    raw data block delimited.
'//	10/23/26.	wmk.	original code; new download columns 9/13/26.
'//
'//	Notes.
'// Liberty raw download columns(pre 9/13/26)
'// Account# Date Check Description Debit Credit Status Balance
'//
'// insert new column at G(6)
'// copy column C(2) to column H(7)
'// remove column C(2)
'// remove column A(0)
'// Liberty raw download columns(post 9/13/26)
'// Date Check Description Debit(-)/Credit(+) Balance [ ] Category
'//
'// insert 1 new column at E(4) move Balance 1 right
'// insert 1 new columns at D(3) move amount to new Credit column
'// copy column B(1) to column G(6)
'// remove column B(1)
'// Target columns
'// Date Description Debit Credit Acct Ref


'// constants.
const LB_COLDATE=0			'// LB date column
const LB_COLCHECK=1			'// LB check column
const LB_COLDESC=2			'// LB desc column
const LB_COLDEBIT=3			'// LB debit column (-)
const LB_COLCREDIT=3		'// LB credit column (+)
const LB_COLSTATUS=6		'// LB status column
const LB_COLBALANCE=4		'// LB balance column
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

	'// download has no headers.
	if iBankItemCnt = 0 then
		GoTo NoItems
	endif
	lStartRow = oRange.StartRow
	
'// Liberty raw columns
'// Date Check Description Debit(-)/Credit(+) Balance [ ] Category
'// insert 2 new column at E(4) move Balance 2 right
'// insert 1 new column at D(3) move amount to new Credit column
'// copy column B(1) to column G(6)
'// remove column B(1)
'// Target columns
'// Date Description Debit Credit Acct Ref
	oImportSheet.Columns.insertByIndex(LB_COLBALANCE,2)	'// move bal 2 column right
	oImportSheet.Columns.insertByIndex(LB_COLDEBIT,1)	'// move amt column right to credit

'// copy column LBCOLCHECK(1) to column LBCOLNWCHECK(7)
    '// copy data from column D to column G.
    '//  TransDate TransPost Description Category Type Amount Category
    '//  in column 2 (Description import column) remove "Merchandise Purchase "
	for i = 0 to iBankItemCnt-1
		lCurrRow = i
		oCell = oImportSheet.getCellByPosition(LB_COLCHECK,lCurrRow)
		oTargCell = oImportSheet.getCellByPosition(LB_COLNWCHECK,lCurrRow)
		oTargCell.String = oCell.String		
		
		'// remove 'MERCHANDISE PURCHASE ' from Description column start.
		oCell = oImportSheet.getCellByPosition(LB_COLDESC,lCurrRow)
		if strcomp(left(oCell.String,21),"MERCHANDISE PURCHASE ") = 0 then
		 oCell.String = right(oCell.String,len(oCell.String)-21)
		endif
	next i

'// remove orig check column.
	oImportSheet.Columns.removeByIndex(1,1)	'// remove orig Check column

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
		
        '// fix up values (debits are -, credits are +)
		iStatus = fRectValsM1(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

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
	msgBox("ImportLB1 - unprocessed error.")
	GoTo NormalExit

NoItems:
	msgBox("ImportLB1 - no banking transactions.")
	GoTo NormalExit
	
End Sub		'// end ImportLB1 10/23/26.
'/**/
