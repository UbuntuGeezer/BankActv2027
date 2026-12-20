'// CellColor.bas
'//---------------------------------------------------------------
'// CellColor - return background color value from cell.
'//		wmk. 5/29/20.
'//---------------------------------------------------------------

public function CellColor(plCol, plRow) As Long

'//	Usage.	<target> = <function-name>( <parameters> )
'//
'//		<parameters description>
'//
'// Entry.	<entry conditions>
'//
'//	Exit.	<target> = <result>
'//
'// Calls.	<other subs/functions called>
'//
'//	Modification history.
'//	---------------------
'//	5/29/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.

dim lVar as Long
dim oDoc as Object
dim oRange as Object
dim oSheets as Object
dim oSel as Object
dim oColorCell as Object
dim oSheet as Object

oRange = new com.sun.star.table.CellRangeAddress

	'// code.
	lVar = 0	
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()			'// get sheet collection
	oSel = oDoc.getCurrentSelection()	'// get current cell selection(s) info
	oRange = oSel.RangeAddress			'// extract range information
	oSheet = oSheets.getByIndex(oRange.Sheet)
	oColorCell = oSheet.getCellByPosition(plCol, plRow)

'	lVar = oColorCell.CellBackColor
	lVar = oColorCell.getPropertyValue("CellBackColor")	
	CellColor = lVar

end function 	'// end CellColor
'/**/
'// SetCellColor.bas
'//---------------------------------------------------------------
'// SetCellColor - Set background color value in cell.
'//		wmk. 6/1/20.
'//---------------------------------------------------------------

public function SetCellColor(plCol, plRow, plColor) As Integer

'//	Usage.	<target> = <function-name>( <parameters> )
'//
'//		<parameters description>
'//
'// Entry.	<entry conditions>
'//
'//	Exit.	<target> = <result>
'//
'// Calls.	<other subs/functions called>
'//
'//	Modification history.
'//	---------------------
'//	5/29/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.

dim iRetVal As Integer
dim oDoc as Object
dim oRange as Object
dim oSheets as Object
dim oSel as Object
dim oColorCell as Object
dim oSheet as Object
dim sCellStr as String
dim lColor as Long
dim lNewColor as Long
dim sStyle as String
dim oRangeAdd as Object

'oRange = new com.sun.star.table.CellRangeAddress
'//----------in Module error handling setup-------------------------------
'// LogError setup snippet.
const csERRUNKNOWN="ERRUNKNOWN"
'// add additional error code strings here...
Dim sErrName as String		'// error name for LogError
Dim sErrMsg As String		'// error message for LogError

'//-----------error handling setup-----------------------
'// Error Handling setup snippet.
	const sMyName="SetCellColor"
	dim lLogRow as long		'// cell row working on
	dim lLogCol as Long		'// cell column working on
	dim iLogSheetIx as Integer	'// sheet index module working on
	dim oLogRange as new com.sun.star.table.CellRangeAddress
'//	dim oDoc as Object		'// ThisComponent
'//	dim oSheets as Object	'// oDoc.Sheets
'//	code to put sheet index into oLogRange.Sheet
'	oLogRange.Sheet = iLogSheetIx
'	oLogRange.StartColumn = lLogCol
'	oLogRange.StartRow = lLogRow
'	oLogRange.EndRow = lLogRow
'	oLogRange.EndColumn = lLogCol
'	Call ErrLogSetup(oLogRange, sMyName)
'//OR
'	dim sCallerModule As String
'	sCallerModule = ErrLogGetModule()'// preserve previous module
	ErrLogSetModule(sMyName)		'// set this module name
	ErrLogSetRecording(true)		'// turn on log recording
'	ErrLogSetErrDisplay(false)		'// to turn off msgBox
'	ErrLogSetRecording(false)	'// to turn off log recording
'	ErrLogDisable()					'// kill all error logging
	'// on exit...
'	ErrLogSetModule(sCallerModule)	'// restore previous module
'//-----------end in Module error handling setup-----------------------
dim Doc as Object
dim iSheetIx as Integer
dim oGLSheet as Object
dim sGLSheet as String
dim iBrkPt as Integer
	'// code.
	Doc = ThisComponent			'// set up for sheet access within document
'XRay Doc
	oSel = Doc.getCurrentSelection()	'// get current cell selection(s) info
	oRange = oSel.RangeAddress			'// extract range information
'xRay oRange
	iSheetIx = oRange.Sheet				'// get sheet index value

'//------------error handling setup code.--------------------
	iLogSheetIx = iSheetIx
	oLogRange.Sheet = iLogSheetIx
	lLogCol = oRange.StartColumn
	lLogRow = oRange.StartRow
	oLogRange.StartColumn = lLogCol
	oLogRange.StartRow = lLogRow
	oLogRange.EndRow = lLogRow
	oLogRange.EndColumn = lLogCol
	Call ErrLogSetup(oLogRange, sMyName)
'//-----------end error handling setup-----------------------

	oGLSheet = Doc.Sheets(iSheetIx)		'// set up sheet object
'XRay oGLSheet
	sGLSheet = oGLSheet.CodeName			'// get this sheet name

iBrkpt=1	

'//-----------Debugging
'msgBox("Currently working in sheet: "+sGLSheet
'//--------end Debugging
dim lGLStartRow as Long
dim lGLEndRow as Long
dim lGLRowCount as Long
dim lGLNewRow as Long
dim lGLCurrRow as Long
dim lNRowsSelected as Long
dim lTransCount as Long
dim bOddRowCount as Boolean

	'// set row bounds from selection information
	lGLStartRow = oRange.StartRow
	lGLEndRow = oRange.EndRow
	lGLRowCount = lGLEndRow-lGLStartRow
	lGLNewRow = lGLStartRow - 2			'// kludge new row for loop
	lGLCurrRow = lGLStartRow - 2		'// current GL processing row preset for increment
	lNRowsSelected = lGLEndRow+1 - lGLStartRow
	lTransCount = lNRowsSelected/2	'// get transaction count (2 rows per)
	bOddRowCount = lTransCount*2 <> lNRowsSelected
	
	'// ensure there is at least 1 transaction and that the user selected a valid
	'// starting point (selection starts with 2 rows that have the same date,
	'// same transaction description, and a debit field in one and a credit field
	'// in the other...
	
'iBrkPt = 1	'// breakpoint line	

	'// and extract date, transaction,
	'// credit amount, and COA account number cells
'	for i = 1 to lTransCount

		lGLCurrRow = lGLCurrRow + 2	'// advance to next entry
dim oCellDate as Object
dim oCellTrans as Object
dim oCellDebit as Object
dim oCellCredit as Object
dim oCellAcct as Object
dim oCellRef as Object
		'// load 1st transaction line row from GL sheet
		oCellDate = oGLSheet.getCellByPosition( COLDATE, lGLCurrRow)
		oCellTrans = oGLSheet.getCellByPosition( COLTRANS, lGLCurrRow)
		oCellDebit = oGLSheet.getCellByPosition( COLDEBIT, lGLCurrRow)
		oCellCredit = oGLSheet.getCellByPosition( COLCREDIT, lGLCurrRow)
		oCellAcct = oGLSheet.getCellByPosition( COLACCT, lGLCurrRow)
		oCellRef = oGLSheet.getCellByPosition( COLREF, lGLCurrRow)

'	oTrans = oCellTrans.Text
'XRay oTrans
'	oCellTrans = oGLSheet.getCellByPosition(COLTRANS, lThisRow)
'	oTrans = oCellTrans.Text
'	sTrans = oTrans.String
dim sTrans as String
	sTrans = oCellTrans.String
	GoTo NewCode

'//---------------------------------------------------------------------------------------

	'// code.
	iRetVal = 0
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()			'// get sheet collection
	oSel = oDoc.getCurrentSelection()	'// get current cell selection(s) info
	oRange = oSel.RangeAddress			'// extract range information
	oSheet = oSheets.getByIndex(oRange.Sheet)
'//----------------------------------------------------------------------------------	

NewCode:
		'// extract date information from 1st row of transaction
'		oDate = oCellDate.Text
'XRay oDate
dim sDate as String
		sDate = oCellDate.Text.String
		
		'//$	New code to add into PlaceTransM
		if Len(Trim(sDate)) = 0 then
			sErrName = "ERRBADDATE"
			sErrMsg = "Date field empty - skipping"
			GoTo ErrHandler
		endif
		
iBrkpt=1
'		sStyle = oDate.CellStyle
'dim sStyle as String
dim lDateFormat as Long
dim sMonth as String
		sStyle = oCellDate.Text.String
'		lDateFormat = oDate.NumberFormat
		lDateFormat = oCellDate.Text.NumberFormat
		sMonth = GetMonthName(sDate)		'// get month search name

iBrkpt = 1	'// breakpoint line
		
		'// load 2nd transaction line row from GL sheet
dim lGLNextRow as Long
dim iStatus as Integer

		lGLNextRow = lGLCurrRow + 1
		
		'// check that 2nd row is not beyond selection
		if lGLNextRow > lGLEndRow then
			sErrName = "ERRBADSEL"
			sErrMsg = "Selection ends in mid-transaction!" _
					+CHR(13)+CHR(10)+ "Check last row selection of transaction"	
			
'			iStatus = msgBox("Selection ends in mid-transaction!"_
'					+CHR(13)+CHR(10)+ "Check last row selection of transaction")	
'			oCellDate.Text.CellBackColor = YELLOW
			oCellDate.Text.CellBackColor = plColor
			iStatus = ERRCONTINUE
'			exit For
			'//$ New code to add to PlaceTransM
			GoTo ErrHandler
			
		endif	'// end would advance past last row conditional
	GoTo NormalExit
		
'//----------------------------------------------------------------------------
msgBox("Sheet name: " + oSheet.CodeName)
	oRangeAdd = new com.sun.star.table.CellRangeAddress
	oRangeAdd.Sheet = oSheet.RangeAddress.Sheet
	oRangeAdd.StartColumn = plCol
	oRangeAdd.EndColumn = plCol
	oRangeAdd.StartRow = plRow
	oRangeAdd.EndRow = plRow + 1
	
	'// insert new cell into sheet
'	oLogSheet.insertCells(oRangeAdd,_
'						com.sun.star.sheet.CellInsertMode.ROWS)
	oSheet.insertCells(oRangeAdd, com.sun.star.sheet.CellInsertMode.ROWS)

	oColorCell = oSheet.getCellByPosition(plCol, plRow)
'XRay oColorCell
	sCellStr = oColorCell.String
	sStyle = oColorCell.Text.CellStyle
	lColor = oColorCell.getPropertyValue("CellBackColor")
	lNewColor = plColor
	oColorCell.CellBackColor = lNewColor
	GoTo NormalExit
'//---------------------------------------------------------------			
'	oColorCell.setPropertyValue("CellBackColor", lNewColor)
	oColorCell.Text.CellStyle = sStyle
'// Cell.Type = 1 formula? 0=EMPTY 1=VALUE 2=TEXT 3=FORMULA
'	oColorCell.Formula.CellBackColor = lNewColor
	dim iType as Integer
'	iType = oColorCell.getPropertyValue("Type")
	iType = oColorCell.Type
dim oH as Object
	oH = oColorCell.CellProtection
'XRay oH
	dim bResetLockFlag as Boolean
	bResetLockFlag = false
	if oH.IsLocked = true then
		oH.IsLocked = false
		bResetLockFlag = true
	endif
	oColorCell.CellProtection = oH
	
	oColorCell.setValue(4)
	oColorCell.CellBackColor = lNewColor
	
'	dim bResetLockFlag as Boolean
'	bResetLockFlag = false
'	if oColorCell.CellProtection.IsLocked then
'		oColorCell.CellProtection.IsLocked = false
'		bResetLockFlag = true
'	endif
'	oColorCell.Text.CellBackColor = lNewColor
''	oColorCell.Text.String = sCellStr
''	oColorCell.SetPropertyValue("String", "Test")
'	oColorCell.setString("Test")
'	if bResetLockFlag then
'		oColorCell.CellProtection.IsLocked = true
'	endif
ErrHandler:
	iRetVal = -1
	oCellDate.Text.CellBackColor = plColor
	Call LogError(sErrName, sErrMsg)
	
NormalExit:
	SetCellColor = iRetVal
	
end function 	'// end SetCellColor
'/**/
