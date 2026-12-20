'// ImportSW.bas
'//---------------------------------------------------------------
'// ImportSW - Import Southwest Visa statement transactions.
'//		12/3/22.	wmk.	12:32
'//---------------------------------------------------------------

public sub ImportSW()

'//	Usage.	macro call or
'//			call ImportSW()
'//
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
'// 11/9/22.	wmk.	original code; adapted from ImportCB.
'// 11/10/22.	wmk.	bug fix; category lost in transactions.
'// 12/3/22.	wmk.	bug fix; insert column at D, not C; documentation clarified
'//             for statements.
'//
'//	Notes. Use this import when processing "statement" downloads.
'// Chase credit raw download columns
'//     A         B         C          D       E     F     G
'// TransDate TransPost Description Category Type Amount Memo
'// TransDate TransPost Description Category Type Amount Category

'// TransDate Description Category    Type   Amnount Memo
'// TransDate Description            Category Type Amount Memo
'// Amount is - if charge
'//           + if payment
'//  (use WF banking stuff for setting these values)
'//
'// remove headers row if present
'// copy data from column D to G
'//  TransDate TransPost Description Category Type Amount Category
'// delete column B (Transaction posting date)
'//  TransDate Description Category    Type   Amnount Memo
'// insert column before column D
'// copy data from column F to column C
'// delete column F
'//
'// Transformed data:
'// TransDate  Description  Amount  Category  Type  Memo

'// constants.
const COL_B = 1
const COL_C = 2
const COL_D = 3
const COL_E = 4
const COL_F = 5
const COL_G = 6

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

dim lCurrRow	As Long			'// current row
dim oCell		As Object		'// current cell copying
dim oTargCell	As Object		'// target cell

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

	'// remove row 0 if headers row.
	oCell = oImportSheet.getCellByPosition(0,0)
	if strcomp(oCell.String, "Transaction Date") = 0 then
		oImportSheet.Rows.removeByIndex(0,1)
	endif
	
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

    '// copy data from column D to column G.
    '//  TransDate TransPost Description Category Type Amount Category
	for i = 0 to iBankItemCnt-1
		lCurrRow = i
		oCell = oImportSheet.getCellByPosition(COL_D,lCurrRow)
		oTargCell = oImportSheet.getCellByPosition(COL_G,lCurrRow)
		oTargCell.String = oCell.String		
	next i

	'// delete column B.
	'//      A         B          C      D      E      F
    '//  TransDate Description Category Type Amount Category
	oimportSheet.Columns.removeByIndex(COL_B,1)

    '// insert column at C.
	'//      A         B          C      D      E      F      G
    '//  TransDate Description       Category Type  Amount Category
	oImportSheet.Columns.insertByIndex(COL_C,1)
	
    '// copy data from column F to column C.
	'//      A         B          C       D       E      F      G
    '//  TransDate Description  Amount Category Type  Amount Category
	for i = 0 to iBankItemCnt-1
		lCurrRow = i
		oCell = oImportSheet.getCellByPosition(COL_F,lCurrRow)
		oTargCell = oImportSheet.getCellByPosition(COL_C,lCurrRow)
		oTargCell.setValue(oCell.GetValue())		
	next i

    '// delete column F.
	'//      A         B          C       D       E      F     
    '//  TransDate Description  Amount Category Type  Category 
	oImportSheet.Columns.removeByIndex(COL_F,1)

	'// insert 1 columns at column C for [Debit]
	'//      A         B          C       D       E      F        G     
    '//  TransDate Description          Amount Category Type  Category 
	oImportSheet.Columns.insertByIndex(COL_C,1)	'// move amounts over 1 column right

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
		
		iStatus = fInsRowM(oRange, cnSWChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

    '// delete column F "Sale", etc.
	'//      A         B          C       D       E         F     
    '//  TransDate Description          Amount  Category Category 
	oimportSheet.Columns.removeByIndex(COL_F,1)

		'// column F is now the reference column (category)
		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
	'//      A         B          C       D       E           F     
    '//  TransDate Description   Debit   Credit  COA Acct  Category 
		SetSWAccounts(oRange)
	endif		'// end have bank items conditional
    
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportSW - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportSW	11/9/22.
'/**/
