'// ImportAmex0.bas
'//---------------------------------------------------------------
'// ImportAmex0 - Import AmerianExpress Online credit transactions.
'//		12/10/26.	wmk.
'//---------------------------------------------------------------

public sub ImportAmex0()

'//	Usage.	macro call or
'//			call ImportFB()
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
'// 12/10/26.   raw download comments delimited.
'// 12/31/25.	wmk.	original; cloned from ImportFB.
'//
'//	Notes.
'// The Amex .csv transactions download columns:
'// Date    Desc    Amt
'//
'// insert 2 columns at column D (empty credit, account)
'// Date    Desc   Debit   (Credit)   (Account)
'//

'// constants.
const FB_COLDATE=0			'// FB date column
const FB_COLAMT=4			'// FB amount column
const FB_COLREF=3			'// FB reference column
const FB_COLDESC=2			'// FB transaction desc column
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
dim oSheet		As Object		'// any sheet for now..
dim sNewSheetName	As String	'// 1st new sheet
dim sTargSheetName	As String	'// target sheet for double-entry

	'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()
	oSheet = oSheets(0)
	
	'// get sheet name from "ToDo" cell E3
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,2)
	sSheetName = oSheetCell.String
	sNewSheetName = sSheetName & "_2"

	'// copy download sheet to sheet 1
	oSheets.copyByName(sSheetName, sNewSheetName,1)
	oImportSheet = oDoc.Sheets.getByIndex(1)  '// sNewSheetName
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

'// jump into <name>_2 sheet at A1.
rem ----------------------------------------------------------------------
sSrcCell = "$A$1"
dim document	As Object
dim dispatcher	As Object
	document   = ThisComponent.CurrentController.Frame
	dispatcher = createUnoService("com.sun.star.frame.DispatchHelper")
dim args9(0) as new com.sun.star.beans.PropertyValue
	args9(0).Name = "ToPoint"
	'args1(0).Value = "$A$6"
	args9(0).Value = "$'" & sNewSheetName &  "'." & sSrcCell

	dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args9())

	'// get row count.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection
	oRange = oSel.RangeAddress
	oSheet = oDoc.Sheets(oRange.Sheet)
	iSrcRow = 0
dim iAxRowCount	As Integer
dim sNewStr		As String
	iAxRowCount = iBankItemCnt


'// now fix date formats.
rem ----------------------------------------------------------------------
dim args10(0) as new com.sun.star.beans.PropertyValue

	for i = 0 to iAxRowCount-1
		args10(0).Name = "ToPoint"
		'args1(0).Value = "$A$6"
		srcCell = fsGetCellName(0,i)
		args10(0).Value = "$'" & sNewSheetName &  "'." & sSrcCell
		dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args10())
		dispatcher.executeDispatch(document, ".uno:NumberFormatDate", "", 0, Array())
	next i


'// <sheetname>_2 is now the "raw" data.
'//  0/A   1/B      2/C    3/D    4/E
'// Date Description  Amount 
'//  0      1      		2      3      4    5
'// Date [Desc] [Debit] Credit <coa> Ref
'// move column 2/C data to column 1/B [Desc]
'// move column 3/D (Type) to column 5/F [Ref]
'// move column 4/E (Amount) to column 3/D <debit>
'// insert column at 4 (credit)
const COL_A = 0
const COL_B = 1
const COL_C = 2
const COL_D = 3
const COL_E = 4
const COL_F = 5

'// insert debit column at Column C.
	'// insert column for debit
	oSheet.Columns.insertByIndex(COL_C, 1)

'// insert account column at Column E.
	oSheet.Columns.insertByIndex(COL_E, 1)

	'// if have banking items, process date, transaction, amounts	
	if iAxRowCount > 0 then

		oMoveRange.Sheet = oRange.Sheet
		oMoveRange.StartColumn = COL_A
		oMoveRange.EndColumn = COL_F
		oMoveRange.StartRow = 0
		oMoveRange.EndRow = iFBRowCount-1

		'// fix up date fields
		iStatus = fFixDateM(oMoveRange)		'// fix up date fields
		if iStatus < 0 then
'			iRetValue = iStatus
			GoTo ErrorHandler
		endif

		iStatus = fRectTextM(oMoveRange)	'// fix up transaction fields
		if iStatus < 0 then
'			iRetValue = iStatus
			GoTo ErrorHandler
		endif
		
		iStatus = fRectCValsM(oMoveRange)	'// fix up values
		if iStatus < 0 then
'			iRetValue = iStatus
			GoTo ErrorHandler
		endif
		
		iStatus = fInsCrRowM(oMoveRange, cnFBChargeCOA)	'// insert counter entry with COA
		if iStatus < 0 then
'			iRetValue = iStatus
			GoTo ErrorHandler
		endif
	endif		'// end have bank items conditional

'// at this point iAxRowCount should be half the total rows.
dim dbug as integer
	oMoveRange.EndRow = (2*iAxRowCount)-1
	SetFBAccounts(oMoveRange)

NormalExit:
	exit sub
	
ErrorHandler:
	msgbox("ImportAmex - unprocessed error.")
	GOTO NormalExit
	
end sub		'// ImportAmex      12/10/26.
'/**/
