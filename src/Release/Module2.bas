REM  *****  BASIC  *****

'// Module2Hdr.bas
'// Bank_Activity_2026.ods Module2
'//		1/26/26.	wmk.
'// Module2 - Supplementary macros for Bank Activity Download Spreadsheet
'// and some first-attempt subs/functions for manipulating sheet information.
'//
'//	Index to subs/functions/macros.
'// -------------------------------
'// CellAdd - return cell address string.
'// CellColor - return background color value from cell.
'// CellStyle - access and expose CellStyle attribute.
'// ColIns - Insert columns example.
'// ColorValue - get color value of cell.
'// CurrSel - Display information about current cell selection.
'// GetBankItemCnt - Get downloaded item count from bank download.
'// ImportWF - Import WellsFargo banking transactions.
'// ImportCB - Import Chase Bank charge (copy/paste) activity.
'// ImportCB1 - Import Chase Bank charge (download) activity.
'// ImportCB2 - Import Chase Bank charge (download 2025) activity.
'// InsRow - Insert accounting entry row above current row.
'// MyRGB - Generate color code from RGB values.
'// RectVals - Rectify values from bank download.
'// RowColEx - row/column examples.
'// RunCOADlg - Run COA Dialog.
'// SheetExists - Determine if sheet exists (no params)
'// SheetPos - return sheet position 0-based
'// SheetName - Return sheet name.
'// SetCellColor - Set background color value in cell.
'// fIdxToCol - convert numerical index to column letter(s).
'// fIdxCol - convert numerical index to column letter(s).
'//
'//	Modification History.
'//	---------------------
'// 1/26/26.	wmk.	cnBOAChargeCOA from 2047 to 2046 to match new COA.
'// 12/17/25.	wmk.	cnBOAChargeCOA (2047) added to constants.
'// 6/1/25.		wmk.	Index manually sorted alphabetically, cnAXwmkChargeCO,
'// 6/1/25.		 cnAXeckChargeCOA Amex COAs added.
'// 6/1/25.		wmk.	(automated) Modification History sorted.
'// 11/8/22.	wmk.	cnChargeCOA constant changed to cnFBChargeCOA; cnSWChargeCOA 
'// 11/8/22.	 added.
'// 7/6/20.		wmk.	RunCOADlg added to subs/functions list 
'// 6/29/20.	wmk.	macros/subs/functions moved here from Module1 
'// 6/29/20.	 SheetExists, SheetExists, 
'// 6/29/20.	 ColorValue, InsRow, RectVals, CurrSel, CellStyle, SheetName 
'// 6/10/20.	wmk.	original code. 
'//
'// Notes. Macros here are not mandatory for Banking library, separated
'// from Module1 which will be placed in user/Banking macro library

'// Module-wide constants for Module2.

const csNumFormatDec2 = 4		'// for this system/Calc (-1,234.56)
const cnBankCOA = 1020			'// COA for checking account
const cnFBChargeCOA = 2041		'// COA for FirstBank cardcharge account
const cnSWChargeCOA = 2043		'// COA for Southwest CB charge account
const cnAXwmkChargeCOA = 2044	'// COA for American Express wmk charge account
const cnAXeckChargeCOA = 2045	'// COA for American Express eck charge account
const cnBOAChargeCOA = 2046		'// COA for BankofAmerica Visa charge account

'// end Module2Hdr		1/26/26.
'/**/
'// Main.bas
Sub Main
msgbox("Macro Key Definitions" & chr(13) & chr(10)_
       & "ctrl-3 - Enter Transaction" & chr(13) & chr(10)_
       & "ctrl-4 - Select from Chart of Accounts" & chr(13) & chr(10)_
       & "ctrl-5 - Split transaction" & chr(13) & chr(10)_
       & "ctrl-6 - Reverse transaction" & chr(13) & chr(10)_
       & "ctrl-7 - Record Transaction(s)")	
End Sub		'// end Main
'/**/
'// CellAdd.bas
'//----------------------------------------------
'// CellAdd - return cell address string.
'//----------------------------------------------
public function CellAdd() as string

Dim oStruct as new com.sun.star.beans.Property
'// dim oStruct as new com.sun.star.table.CellAddress


dim Doc as Object
dim Sheet as Object
'//dim Cell as CellAddress

Doc = ThisComponent
Sheet = Doc.Sheets(0)
'//Cell = Sheet.CellAddressn	'// error CellAddress property/method unknow
'//oStruct = Sheet.CellAddress()	'// same as above

CellAdd = "5:3"
end function 	'// end CellAdd function
'/**/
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
'// CellMovementDemo.bas
public sub CellMovementDemo()

'// Local variables.
dim oDoc		As Object
dim oSel		As Object
dim oRange		As Object
dim iSheetIX	As Integer
dim oSheet		As Object
dim oCell		As Object

'// Code.
	ON ERROR GOTO ErrorHandler
	'// set up sheet object.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)
	oCell = oSheet.getCellByPosition(0,1)	'// get A2
	msgbox("A2 contains " & oCell.String)
	oSheet.Rows.insertByIndex(1, 1)	'// insert new row
	oCell = oSheet.getCellByPosition(0,1)
	msgbox("A2 contains " & oCell.String)
	
	
NormalReturn:
	exit sub

ErrorHandler:
	msgbox("CellMovment - unprocessed error.")
	sRetVal = ""
	GOTO NormalReturn

end sub			'// end CellMovement
'/**/
'// CellStyle.bas
'//-----------------------------------------------
'// CellStyle - access and expose CellStyle attribute.
'//-----------------------------------------------

'// Try to access cell style.
public sub CellStyle

 dim Doc as object
 dim Controller as object
 dim Sheet as object
 dim oCell as object
 dim iStatus as integer
 dim sStyle as string
 dim oColor as object
 dim iColor as integer	'// overflows if anything but white
 dim fColor as single
 dim lColor as long
 
 
 
 '// get info on which cell is active
Doc = ThisComponent
Controller = Doc.CurrentController
'// oCell = getActiveCell(ThisComponent.getCurrentController())
oCell = Doc.getCurrentSelection()
iStatus = msgbox(" Active cell is row: " + (oCell.CellAddress.Row+1)+CHR$(13)+CHR$(10) _
               + "             column: " + (oCell.CellAddress.Column+1))
sStyle = oCell.CellStyle
'//oColor = oCell.CellBackColor
'//iColor = oCell.CellBackColor overflows if other than white
fColor = oCell.CellBackColor
lColor = oCell.CellBackColor
iStatus = msgbox(" CellStyle is: " + sStyle)
iStatus = msgbox(" CellBackColor is: " +fColor)
iStatus = msgbox(" CellBackColor is: " +lColor)


'//
'//Sheet = Doc.Sheets.getByIndex(0)
'//Cell = Sheet.getCellByPosition(4,4)
'//Controller.Select(Cell)
end sub	'// end CellStyle
'/**/
'// ColIns.bas
'//----------------------------------------------
'// ColIns - Insert columns example.
'//----------------------------------------------
sub ColIns
'//Documentation note.png 	The Rows and Columns lists can be accessed through an index in Apache OpenOffice Basic. The real API call is : Sheet.getColumns.getByIndex(1)
'//Documentation note.png 	VBA : Unlike in VBA, the first column has the index 0 and not the index 1.
'//
'//
'//Inserting and Deleting Rows and Columns
'//
'//The Rows and Columns objects of a sheet can access existing rows and columns as well as insert and delete them.

Dim Doc As Object
Dim Sheet As Object
Dim NewColumn As Object
 
Doc = ThisComponent
Sheet = Doc.Sheets(0)
 
Sheet.Columns.insertByIndex(3, 1)
Sheet.Columns.removeByIndex(5, 1)
end sub		'// end ColIns
'/**/
'// ColorBValue.bas
'//-----------------------------------------------
'// ColorValue - get color value of cell.
'//		6/29/20.	wmk.
'//-----------------------------------------------
public function ColorValue() as long

'// Note: modify so can determine colorvalue of passed cell.
'// imported from Module1

 dim Doc as object
 dim Controller as object
 dim oSheet as object
 dim oCell as object
 dim iStatus as integer
 dim sStyle as string
 dim oColor as object
 dim iColor as integer	'// overflows if anything but white
 dim fColor as single
 dim lColor as long
 dim oRange as object
 dim sColor as string
 
 
 '// get info on which cell is active
Doc = ThisComponent
Controller = Doc.CurrentController
'// oCell = getActiveCell(ThisComponent.getCurrentController())
oCell = Doc.getCurrentSelection()

'//if oCell <> null then 	'// if invoked on sheet startup
	oSheet = Doc.Sheets.GetByIndex(0)
	iStatus = msgbox(" Active cell is row: " + (oCell.CellAddress.Row+1)+CHR$(13)+CHR$(10) _
               + "             column: " + (oCell.CellAddress.Column+1))
	sStyle = oCell.CellStyle
	oRange = oSheet.RangeAddress
	iStatus = msgbox(" Cell Top:Left is: " + "Row " + oRange.StartRow+1)
'//iStatus = msgbox(" CellBackColor is: " +fColor)
'//oColor = oCell.CellBackColor
'//iColor = oCell.CellBackColor overflows if other than white
	fColor = oCell.CellBackColor
	lColor = oCell.CellBackColor
	sColor = Hex(lColor)
	iStatus = msgbox(" CellStyle is: " + sStyle)
	iStatus = msgbox(" CellBackColor is: " +fColor)
'	iStatus = msgbox(" CellBackColor is: " +Hex(lColor))
	iStatus = msgbox(" CellBackColor is: " +sColor)
	ColorValue = lColor
'else
'	ColorValue = 0
'endif

end function	'// end ColorValue	6/29/20
'/**/
'// CurrSel.bas
'//------------------------------------------------------------
'// CurrSel - Display information about current cell selection.
'//		8/31/20.	wmk.
'//------------------------------------------------------------
public sub CurrSel

'//	Usage.	macro call or
'//			call CurrSel
'//
'// Entry.	user has selected cell or range of cells in sheet
'//
'//	Exit.	msgbox displayed with cell range information in both index
'//         and name formats
'//
'//	Modification history.
'//	---------------------
'//	5/15/20		wmk.	original code
'// 8/31/20.	wmk.	correct mismatched paren in msgbox call
'//
'//	Notes. This demonstrates the use of service modules in the
'//		sun.star.table.<property> definitions to instantiate (via "new")
'//		objects that are relevant cell information; see XRay of the
'//		variable at runtime to expose the fields and methods within the
'//		scope of the source code definitions.
'//		Also note that the CellAddress property is null if a range is
'//     selected, rather than a single cell.

'//	local variables.

 dim Doc as object
 dim Controller as object
 dim oSheet as object
 dim oCell as object
 dim lStartRow, lEndRow as long
 dim lStartCol, lEndCol as long
 dim iStatus as integer
 dim iSheetIx as integer											'//	mod051520
 dim oRange as object
 dim sRange as string
 
 Dim CellRangeAddress As New com.sun.star.table.CellRangeAddress
 Dim CellAddress As New com.sun.star.table.CellAddress

	'// code.

	'// get info on which cell is active
	Doc = ThisComponent
	Controller = Doc.CurrentController
	oCell = Doc.getCurrentSelection()
	oSel = Doc.getCurrentSelection()								'//	mod051520
	oRange = oSel.RangeAddress										'//	mod051520
	iSheetIx = oRange.Sheet											'//	mod051520
	
	'// manipulate the CellAddress object (side illustration)
'CellAddress = Doc.GetCurrentSelection()	'// throws error
'// note: the following code only works if the CellAddress object is instantiated
'// using the Basic extension New with the com..table.CellAddress object
	CellAddress.Sheet = 0
	CellAddress.Row = 0
	CellAddress.Column =5

'oRange = Doc.getCurrentRange()			'// throws error
	oRange = oCell.RangeAddress				'// new test
	lStartRow = oRange.StartRow
	lStartCol = oRange.StartColumn
	sStartCol = fIdxToCol(lStartCol)
	lEndRow = oRange.EndRow
	lEndCol = oRange.EndColumn
	sEndCol = fIdxToCol(lEndCol)
	iStatus = msgbox("Indexed Selection Address"+CHR(13)+CHR(10)_
			+"RangeAddress: StartRow = "+lStartRow+CHR(13)+CHR(10)_         
			+"RangeAddress: StartColumn = "+lStartCol+CHR(13)+CHR(10)_
			+"RangeAddress: EndRow   = "+lEndRow+CHR(13)+CHR(10)_
			+"RangeAddress: EndColumn = "+lEndCol)
	iStatus = msgbox("Named Selection Address"+CHR(13)+CHR(10)_
			+"RangeAddress: StartRow = "+(lStartRow+1)+CHR(13)+CHR(10)_         
			+"RangeAddress: StartColumn = "+sStartCol+CHR(13)+CHR(10)_
			+"RangeAddress: EndRow   = "+(lEndRow+1)+CHR(13)+CHR(10)_
			+"RangeAddress: EndColumn = "+sEndCol)

	'// just for fun, instantiate a sheet object.
	oSheet = Doc.Sheets.getByIndex(iSheetIx)						'//	mod051520

'//--------------
'// next 3 lines throw an error....
'//sRange =oSheet.RangeDescriptor		'// this throws an error
'//istatus = msgbox("Selected range start: Row "+oRange.StartRow)
'//istatus = msgbox("Selected range: "+oRange.Properties)


'//oRange = Doc.SelRangeAddress			'// throws an error
'//---------------

'// note: with a range selected oCell does not have a CellAddress instance
'// must check to see if the pairs of RangeAddress values match before
'// using the CellAddress attribute
	if iStartRow = iEndRow & iStartCol = EndCol then  
		iStatus = msgbox(" Active cell is row: " + (oCell.CellAddress.Row+1)+CHR$(13)+CHR$(10) _
               + "             column: " + (oCell.CellAddress.Column+1))
	endif

'//oRange = oSheet.SelRangeAddress	'// throws error.. SelRangeAddress not in object
'// the following snippet forces selection to cell(4,4)
'oCell = oSheet.getCellByPosition(4,4)
'Controller.Select(oCell)

end sub	'// end CurrSel		8/31/20
'/**/
'// GetBankItemCnt.bas
'//---------------------------------------------------------------
'// GetBankItemCnt - Get downloaded item count from bank download.
'//		7/2/20.	wmk.	19:30
'//---------------------------------------------------------------

public function GetBankItemCnt(piSheetIx As Integer, rpoRange As Object) As Integer

'//	Usage.	iVar = GetBankItemCnt(iSheetIx, oRange )
'//
'//		iSheetIx = sheet index of bank download
'//		oRange = (returned) - bank item range in sheet
'//
'// Entry.	ThisComponent = ptr to spreadsheet
'//			ThisComponent.Sheets(iSheetIx) = worksheet with bank items
'//			 starting at Cel index (0,0)
'//
'//	Exit.	iVar = count of rows of bank items
'//					0 if no nonblank row found within 1st MAX_BLANKROWS
'//			oRange = CellRange of bank items if iVar > 0
'//
'// Calls.	
'//
'//	Modification history.
'//	---------------------
'//	7/2/20.		wmk.	original code
'//
'//	Notes. It is assumed that the worksheet containing the bank items
'//	was created from a bank transaction download, likely a .csv file.
'// GetBankItemCnt will look for the first row with column 0 nonempty
'// the will count rows until another empty row is found. It will search
'// up to 15 (MAX_BLANKROWS) rows looking for the first nonblank row.
'// If no nonblank row is found in that range, the function will return
'// 0.
'//

'//	constants.
const	MAX_BLANKROWS=15		'// maximum empty row count
const	MAX_ITEMCOUNT=500		'// maximum rows to process
const	COLDATE=0				'// date column index
const	COLREF = 5				'// reference column index

'//	local variables.
dim iRetValue 	As Integer	'// returned value
dim sSheetName	As String	'// name of sheet searching in 
dim oDoc		As Object	'// This Component
dim oImportSheet	As Object	'// import sheet object
dim oDateCell	As Object	'// current date cell from import sheet
dim lCurrRow	As Long		'// current row index searching
dim lFirstItem	As Long		'// row index of 1st item found
dim i			As Integer	'// loop counter
dim bEmpty	As Boolean		'// empty row flag
dim oRange 	As new com.sun.star.table.CellRangeAddress


	'// code.
	
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oImportSheet = oDoc.Sheets.getByIndex(piSheetIx)
	sSheetName = oImportSheet.Name
	oRange.Sheet = piSheetIx
	
	lFirstItem = -1
	'// loop extracting column 0 from rows
	for i = 0 to MAX_ITEMCOUNT-1
		lCurrRow = i		'// set current row
		oDateCell = oImportSheet.getCellByPosition(COLDATE, lCurrRow)
		bEmpty = (StrComp(oDateCell.String, "") = 0)
		if bEmpty then	
			if (lFirstItem = -1) then
				if(lCurrRow = MAX_BLANKROWS-1) then
					iRetValue = 0
					GoTo ErrorHandler
				endif
			else
				exit for	'// found delimiting empty row
			endif	'// end max nonempty rows found
		else	
			if (lFirstItem = -1) then
				lFirstItem = i
			endif	'// first nonblank row conditional
		endif	'// end empty row conditional		
		
	next i	'// advance row

	oRange.StartRow = lFirstItem
	oRange.StartColumn = COLDATE
	oRange.EndRow = lCurrRow - 1
	oRange.EndColumn = COLREF
	iRetValue = lCurrRow - lFirstItem
	rpoRange.Sheet = oRange.Sheet
	rpoRange.StartRow = oRange.StartRow
	rpoRange.StartColumn = oRange.StartColumn
	rpoRange.EndRow = oRange.EndRow
	rpoRange.EndColumn = oRange.EndColumn
	
NormalExit:
	GetBankItemCnt = iRetValue
	Exit function
	
ErrorHandler:
	Select Case iRetValue
	Case 0
		msgBox("GetBankItemCnt Sheet name '" + sSheetName + "' - no bank transactions found")
	Case else
		msgBox("GetBankItemCnt Sheet name '" + sSheetName + "' - unprocessed error.")
	end Select
	
	GoTo NormalExit
end function 	'// end GetBankItemCnt		7/2/20
'/**/
'// ImportAmex.bas
'//---------------------------------------------------------------
'// ImportAmex - Import American Express banking transactions.
'//		1/2/26.	wmk.	12:24
'//---------------------------------------------------------------

public sub ImportAmex()

'//	Usage.	macro call or
'//			call ImportAmex()
'//
'// Entry.	Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	download sheet copied to sheet index 1
'//			negative entries recorded in Credit column (charges)
'//			positive entries recorded in Debit column (payments)
'//			known COA values set in Account column
'//
'// Calls. fFixDateM, fRectTextM, fRectCValsM, fInsAXCredRowM, SetAmexAccts.
'//
'//	Modification history.
'//	---------------------
'//	1/2/26.		wmk.	oMoveRange > oRange for SetAmexAccts call.
'// 12/31/25.	wmk.	original; adapted from ImportFB1.
'//
'//	Notes.
'// American Express raw download columns
'// 	Date Amount Description
'// insert 1 column at column 2 (for debit field)
'// Date [Desc] [Debit] Amount Description
'// move column 4 (download desc) to column 1 [Desc]
'// remove column * (4); new column 4 [Account]


'// constants.
const FB2_COLDATE=0			'// FB2 date column
const FB2_COLAMT=1			'// FB2 amount column
'const FB2_COLREF=3			'// FB2 reference column
const FB2_COLDESC=2			'// FB2 transaction desc column
const COLDESC=1				'// Desc column
const COL_C=2				'// Column C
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

	'// insert debit column at Column C.
	'// insert column for debit
	oImportSheet.Columns.insertByIndex(COL_C, 1)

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
		dim nAXChargeCOA	As Integer
		if InStr(sNewSheetName,"wmk") > 0 then
		  nAXChargeCOA = cnAXwmkChargeCOA
		else
		  nAXChargeCOA = cnAXeckChargeCOA
		endif
		iStatus = fInsAXCredRowM(oRange, nAXChargeCOA)	'// make double-entry
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
		SetAmexAccts(oRange)

	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportAmex - unprocessed error.")
	GoTo NormalExit
			
End Sub		'// end ImportAmex	1/2/26.
'/**/
'// ImportAmex0.bas
'//---------------------------------------------------------------
'// ImportAmex0 - Import AmerianExpress Online credit transactions.
'//		12/3/22.	wmk.	05:43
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
'// 12/31/25.	wmk.	original; cloned from ImportFB.
'//
'//	Notes.
'// The Amex .csv transactions download has the following columns:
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
	
end sub		'// ImportAmex
'/**/
'// ImportAmex1.bas
'//---------------------------------------------------------------
'// ImportAmex1 - Import American Express banking transactions.
'//		12/31/25.	wmk.	21:25
'//---------------------------------------------------------------

public sub ImportAmex1()

'//	Usage.	macro call or
'//			call ImportAmex()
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
'// 12/31/25.	wmk.	original; adapted from ImportFB1.
'//
'//	Notes.
'// American Express raw download columns
'// 	Date Amount Description
'// insert 1 column at column 2 (for debit field)
'// Date [Desc] [Debit] Amount Description
'// move column 4 (download desc) to column 1 [Desc]
'// remove column * (4); new column 4 [Account]


'// constants.
const FB2_COLDATE=0			'// FB2 date column
const FB2_COLAMT=1			'// FB2 amount column
'const FB2_COLREF=3			'// FB2 reference column
const FB2_COLDESC=2			'// FB2 transaction desc column
const COLDESC=1				'// Desc column
const COL_C=2				'// Column C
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

	'// insert debit column at Column C.
	'// insert column for debit
	oImportSheet.Columns.insertByIndex(COL_C, 1)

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
		dim nAXChargeCOA	As Integer
		if InStr(sNewSheetName,"wmk") > 0 then
		  nAXChargeCOA = cnAXwmkChargeCOA
		else
		  nAXChargeCOA = cnAXeckChargeCOA
		endif
		iStatus = fInsAXCredRowM(oRange, nAXChargeCOA)	'// make double-entry
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
		SetAmexAccts(oRange)

	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportAmex1 - unprocessed error.")
	GoTo NormalExit
			
End Sub		'// end ImportAmex1	12/31/25.
'/**/
'// ImportBOA.bas
'//---------------------------------------------------------------
'// ImportBOA - Import BOA (Allegiant) credittransactions.
'//		12/17/25.	wmk.	11:16
'//---------------------------------------------------------------

public sub ImportBOA()

'//	Usage.	macro call or
'//			call ImportBOA()
'//
'//
'// Entry.	cnBOAChargeCOA constant defined.
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	<sheet>_2 has imported transactions as double entries.
'//
'// Calls. fFixDateM, fRectTextM, fRectValsM, fInsCRRowM, SetBOAAccounts.
'//
'//	Modification history.
'//	---------------------
'// 12/17/25.	wmk.	original.
'//
'//	Notes. This handles SW Airlines Chase Bank card transactions that have been
'//  copied and pasted from the web page.
'// BOA credit raw download columns
'// Date,RefNo,Payee,Address,Amount
'// THIS IS A CREDIT CARD ACCOUNT, SO THE CHARGES WORK AS FOLLOWS:
'// Amount is - if charge
'//           + if payment
'//
'// Method.
'// remove column 3 > Date, RefNo, Payee, Amount
'// remove column 1 > Date, Payee, Amount
'// (old)insert column at 2 (moves amount to col 3)
'// (old)insert column at 4 (for COA account)


'// constants.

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

	oImportSheet.Columns.removeByIndex(3,1)		'// remove column 3
	oImportSheet.Columns.removeByIndex(1,1)		'// remove column 1
	'// insert 1 columns at column 2 for [Debit]
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right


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
		
		iStatus = fInsCrRowM(oRange, cnBOAChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
		SetBOAAccounts(oRange)

	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportBOA - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportBOA	12/17/25.
'/**/
'// ImportCB.bas
'//---------------------------------------------------------------
'// ImportCB - Import Chase credit "copied" transactions.
'//		7/29/25.	wmk.	08:41
'//---------------------------------------------------------------

public sub ImportCB()

'//	Usage.	macro call or
'//			call ImportCB()
'//
'//
'// Entry.	
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	<exit conditions>
'//
'// Calls. SetSWAccounts.
'//
'//	Modification history.
'//	---------------------
'// 7/29/25.	wmk.	immediate exit with msgbox for ImportCB2.
'// 10/22/22.	wmk.	original code.
'// 12/3/22.	wmk.	documentation clarified for "copied" transactions.	
'//
'//	Notes. This handles SW Airlines Chase Bank card transactions that have been
'//  copied and pasted from the web page.
'// Chase credit raw download columns
'// Date Description Amount
'// THIS IS A CREDIT CARD ACCOUNT, SO THE CHARGES WORK BACKWARDS.
'// Amount is + if charge
'//           - if payment
'//
'// insert column at 2 (moves amount to col 3)
'// insert column at 4 (for COA account)


'// constants.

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
	msgbox("ImportCB - Use newer macro ImportCB2..")
	GOTO ErrorHandler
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

	'// insert 1 columns at column 2 for and [Debit]
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right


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
		
		iStatus = fRectCValsM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		iStatus = fInsCrRowM(oRange, cnSWChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
'		SetSWAccounts(oRange)
	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportCB - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportCB	7/29/25.
'/**/
'// ImportCB1.bas
'//---------------------------------------------------------------
'// ImportCB1 - Import Chase credit "copied" transactions.
'//		7/29/25.	wmk.	08:36
'//---------------------------------------------------------------

public sub ImportCB1()

'//	Usage.	macro call or
'//			call ImportCB1()
'//
'//
'// Entry.	
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	<exit conditions>
'//
'// Calls. SetSWAccounts.
'//
'//	Modification history.
'//	---------------------
'// 7/29/25.	wmk.	immediate exit with msgbox to use ImportCB2.
'// 10/27/23.	wmk.	original code; adapted from ImportCB.
'// 10/28/23.	wmk.	bug fixes setting COA and column F width.
'// Legacy mods.
'// 10/22/22.	wmk.	original code.
'// 12/3/22.	wmk.	documentation clarified for "copied" transactions.	
'//
'// Notes. This handles SW Airlines Chase Bank card transactions that have been
'//  downloaded from the "activity" web page.
'// (ImportCB fields: Date Description Amount)
'// Chase credit "activity" download columns
'// Card,Transaction Date,Post Date,Description,Category,Type,Amount,Memo
'//		category {'Food & Drink', 'Shopping', 'Groceries'...}
'//		type {'Sale', 'Payment', 'Return', 'Fee'..}
'// This is a download account, so the charges work normally.
'// Amount is - if charge
'//           + if payment
'// Transaction date is used, since will match any receipts.
'// Sheet method:
'// (new method)
'// remove column A: TransactionDate, PostDate, Description, Category, Type, Amount, Memo
'// remove column B: TransactionDate, Description, Category, Type, Amount, Memo
'// copy column C to column F (overwrite Memo fields):
'//					 TransactionDate, Description, [Category], Type, Amount, Category
'//	remove columns C, D: TransactionDate, Description, Amount, Category
'// insert new column D: TransactionDate, Description, Amount, [COA], Category
'// insert new column C: TransactionDate, Description, [Debit], Amount, COA, Category
'// now have target: Date, Description, <debit>, Amount, COA, Category
'// (old method)
'// source: Date, Description, Amount
'// target: Date, Description, <debit>, Amount, COA
'// insert column at 2 (moves amount to col 3)
'// insert column at 4 (for COA account)

'// constants.
cnCOL_A = 0		'// column indexes
cnCOL_C = 2
cnCOL_D = 3
cnCOL_F = 5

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
dim sSheetName	As String		'// current sheet name
dim sNewSheetName	As String	'// new sheet name

	'//	code.
	ON ERROR GOTO ErrorHandler
	msgbox("ImportCB1 - use newer macro ImportCB2")
	GOTO ErrorHandler
	oDoc = ThisComponent
dim oDoc2	AS Object
	oDoc2 = ThisComponent.CurrentController
	oSheets = oDoc.getSheets()

	'// get sheet name from "ToDo" cell E3
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,2)
	sSheetName = oSheetCell.String
	
	'// copy download sheet to sheet 1
	sNewSheetName = sSheetName & "_2"
'	oSheets.copyByName(sSheetName, sSheetName + "_2",1)
	oSheets.copyByName(sSheetName, sNewSheetName,1)
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

if 1 = 0 then
'// old method----------------------------
	'// insert 1 columns at column 2 for and [Debit]
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right
'// end old method-------------------------
endif

	'// remove column A (Card).
	oImportSheet.Columns.removeByIndex(cnCOL_A, 1)

	'// remove column B (Post date).
	oImportSheet.Columns.removeByIndex(cnCOL_B,1)

	'// copy column C to column F (Category over Memo).
dim lCurrRow	As Integer
dim oCell		As Object
dim oTargCell	As Object

	for i = 0 to iBankItemCnt-1
		lCurrRow = i
		oCell = oImportSheet.getCellByPosition(cnCOL_C,lCurrRow)
		oTargCell = oImportSheet.getCellByPosition(cnCOL_F,lCurrRow)
		oTargCell.String = oCell.String		
	next i

	'// remove columns C, D (Category,Type).
	oImportSheet.Columns.removeByIndex(cnCOL_C,2)

	'// insert new column D (COA).
	oImportSheet.Columns.insertByIndex(cnCOL_D,1)	'// move Category 1 col right

	'// insert new column C (Debit).
	oImportSheet.Columns.insertByIndex(cnCOL_C,1)	'// move amount 1 col right (credit)

	'// Date, Description, [debit], Amount, [COA], Reference.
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
		
'		iStatus = fRectCValsM(oRange)	'// fix up values (+ is charge, - is payment)
		iStatus = fRectValsM(oRange)	'// fix up values (- is charge, + is payment)
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		iStatus = fInsCrRowM(oRange, cnSWChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		'// set column F (Reference) column width.
'		oImportSheet.Columns(cnCOL_F).setwidth(2050)
		MoveToSheet(sNewSheetName)
		SetCBRefWidth()
		
		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
'		SetSWAccounts(oRange)
	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportCB1 - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportCB1	7/29/25.
'/**/
'// ImportCB2.bas
'//----------------------------------------------------------------
'// ImportCB2 - Import Chase credit "download" (2025) transactions.
'//		6/1/25.	wmk.
'//----------------------------------------------------------------

public sub ImportCB2()

'//	Usage.	macro call or
'//			call ImportCB2()
'//
'//
'// Entry.	
'//			Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit. sheet name copied to .._2 sheet name; fields adjusted
'//	 and double entries made; to the extent possible missing COA fields are set
'//
'// Calls. SetSWAccounts.
'//
'//	Modification history.
'//	---------------------
'// 6/1/25.	wmk.	original code; adapted from ImportCB1.
'// Legacy mods.
'// 10/28/23.	wmk.	bug fixes setting COA and column F width.
'// 12/3/22.	wmk.	documentation clarified for "copied" transactions.	
'// 10/22/22.	wmk.	original code.
'//
'// Notes. This handles SW Airlines Chase Bank card transactions that have been
'//  downloaded from the "activity" web page.
'// (ImportCB fields: Date Description Amount)
'// Chase credit "activity" download columns (revised for 2025)
'// Transaction Date,Post Date,Description,Category,Type,Amount,Memo
'//		category {'Food & Drink', 'Shopping', 'Groceries'...}
'//		type {'Sale', 'Payment', 'Return', 'Fee'..}
'// This is a download account, so the charges work normally.
'// Amount is - if charge
'//           + if payment
'// Transaction date is used, since will match any receipts.
'// Sheet method:
'// (new method CB2) - the new format eliminated the "account" column A
'// start: TransactionDate, PostDate, Description, Category, Type, Amount, Memo
'// remove column B: TransactionDate, Description, Category, Type, Amount, Memo
'// copy column C to column F (overwrite Memo fields):
'//					 TransactionDate, Description, [Category], Type, Amount, Category
'//	remove columns C, D: TransactionDate, Description, Amount, Category
'// insert new column D: TransactionDate, Description, Amount, [COA], Category
'// insert new column C: TransactionDate, Description, [Debit], Amount, COA, Category
'// now have target: Date, Description, <debit>, Amount, COA, Category
'// (old method)
'// source: Date, Description, Amount
'// target: Date, Description, <debit>, Amount, COA
'// insert column at 2 (moves amount to col 3)
'// insert column at 4 (for COA account)

'// constants.
cnCOL_A = 0		'// column indexes
cnCOL_C = 2
cnCOL_D = 3
cnCOL_F = 5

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
dim sSheetName	As String		'// current sheet name
dim sNewSheetName	As String	'// new sheet name

	'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
dim oDoc2	AS Object
	oDoc2 = ThisComponent.CurrentController
	oSheets = oDoc.getSheets()

	'// get sheet name from "ToDo" cell E3
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,2)
	sSheetName = oSheetCell.String
	
	'// copy download sheet to sheet 1
	sNewSheetName = sSheetName & "_2"
'	oSheets.copyByName(sSheetName, sSheetName + "_2",1)
	oSheets.copyByName(sSheetName, sNewSheetName,1)
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

if 1 = 0 then
'// old method----------------------------
	'// insert 1 columns at column 2 for and [Debit]
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right
'// end old method-------------------------
endif

if 1 = 0 then
'// old method CB1-------------------------
	'// remove column A (Card).
	oImportSheet.Columns.removeByIndex(cnCOL_A, 1)
'// end old method-------------------------
endif

	'// remove column B (Post date).
	oImportSheet.Columns.removeByIndex(cnCOL_B,1)

	'// copy column C to column F (Category over Memo).
dim lCurrRow	As Integer
dim oCell		As Object
dim oTargCell	As Object

	for i = 0 to iBankItemCnt-1
		lCurrRow = i
		oCell = oImportSheet.getCellByPosition(cnCOL_C,lCurrRow)
		oTargCell = oImportSheet.getCellByPosition(cnCOL_F,lCurrRow)
		oTargCell.String = oCell.String		
	next i

	'// remove columns C, D (Category,Type).
	oImportSheet.Columns.removeByIndex(cnCOL_C,2)

	'// insert new column D (COA).
	oImportSheet.Columns.insertByIndex(cnCOL_D,1)	'// move Category 1 col right

	'// insert new column C (Debit).
	oImportSheet.Columns.insertByIndex(cnCOL_C,1)	'// move amount 1 col right (credit)

	'// Date, Description, [debit], Amount, [COA], Reference.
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
		
'		iStatus = fRectCValsM(oRange)	'// fix up values (+ is charge, - is payment)
		iStatus = fRectValsM(oRange)	'// fix up values (- is charge, + is payment)
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		iStatus = fInsCrRowM(oRange, cnSWChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		'// set column F (Reference) column width.
'		oImportSheet.Columns(cnCOL_F).setwidth(2050)
		MoveToSheet(sNewSheetName)
		SetCBRefWidth()
		
		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
		SetSWAccounts(oRange)
	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgbox("ImportCB2 - unprocessed error.")
	GoTo NormalExit

end sub		'// end ImportCB2	6/1/25.
'/**/
'// ImportChase.bas
'//---------------------------------------------------------------
'// ImportChase - Import Chase banking transactions.
'//		10/27/23.	wmk.	14:35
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
'//	7/3/20.		wmk.	original code.
'// 10/27/23.	wmk.	header documentation updated; warning messagebox added.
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
	
End Sub		'// end ImportChase 10/27/23.
'/**/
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
'// ImportFB.bas
'//---------------------------------------------------------------
'// ImportFB - Import FirstBank Online credit transactions.
'//		12/3/22.	wmk.	05:43
'//---------------------------------------------------------------

public sub ImportFB()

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
'// 10/25/22.	wmk.	modified for FirstBankcard Visa transacions.
'// 12/3/22.	wmk.	*mawk* dependency documented.
'// Legacy mods.
'//	7/4/22.		wmk.	original code; adapted from ImportWF.
'// Legacy mods.
'// 12/2/20.	wmk.	mod to get download sheet name from ToDo.E3
'//
'//	Notes. *mawk* is used to transform the original download from 5 lines per
'//  entry to single comma-delimited lines, then rearranging the columns to
'// produce the following (awkFBFix.txt, awkFBFix2.txt):
'// Date    Desc    Amt   Category
'//
'// insert 2 columns at column D (empty credit, account)
'// Date    Desc   Debit   (Credit)   (Account)   Category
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
dim iFBRowCount	As Integer
dim sNewStr		As String
	iFBRowCount = iBankItemCnt

if 1=0 then
'//####################################################3
	iFBRowCount = 0	
	bMoreRows = true
	do while bMoreRows
		oCell = oSheet.getCellByPosition(0,iSrcRow)
		bMoreRows = len(oCell.String) > 0
		if bMoreRows then
		 iFBRowCount = iFBRowCount + 1
		 sCellStr = oCell.String
		 oCell.SetFormula(sCellStr)
		 oCell = oSheet.getCellByPosition(4,iSrcRow)
		 sCellStr = oCell.String
		 if strcomp(mid(sCellStr,1,1),"-") <> 0 then
		   sNewStr = mid(sCellStr,instr(sCellStr,"$")+1,99)
		 else
		   sNewStr = "-" & mid(sCellStr,instr(sCellStr,"$")+1,99)
		 endif
		 oCell.SetFormula(sNewStr)
		 oCell.NumberFormat = csNumFormatDec2	 
	 	endif
	 	iSrcRow = iSrcRow + 1
    loop
'///################################################
endif

'// now fix date formats.
rem ----------------------------------------------------------------------
dim args10(0) as new com.sun.star.beans.PropertyValue

	for i = 0 to iFBRowCount-1
		args10(0).Name = "ToPoint"
		'args1(0).Value = "$A$6"
		srcCell = fsGetCellName(0,i)
		args10(0).Value = "$'" & sNewSheetName &  "'." & sSrcCell
		dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args10())
		dispatcher.executeDispatch(document, ".uno:NumberFormatDate", "", 0, Array())
	next i


'// <sheetname>_2 is now the "raw" data.
'//  0/A   1/B      2/C    3/D    4/E
'// Date  blank Description Ref Amount >
'//  0      1      2      3      4    5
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
	if iFBRowCount > 0 then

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

'// at this point iFBRowCount should be half the total rows.
dim dbug as integer
	oMoveRange.EndRow = (2*iFBRowCount)-1
	SetFBAccounts(oMoveRange)

NormalExit:
	exit sub
	
ErrorHandler:
	msgbox("ImportFB - unprocessed error.")
	GOTO NormalExit
	
end sub		'// ImportFB
'/**/
'// ImportFB1.bas
'//---------------------------------------------------------------
'// ImportFB1 - Import FirstBankcard transactions.
'//		2/10/22.	wmk.	20:38
'//---------------------------------------------------------------

public sub ImportFB1()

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
'//	2/10/22.		wmk.	original code; adapted from ImportWF.
'//	Notes.
'// FirstBankcard raw download columns
'// Date, Post, Description, Category, Amt
'// remove column 1 (Post)
'// insert 2 columns at column 1 (Description)
'// move all data from column 5 (Amt) to new Credit (column 3)

'// Wells Fargo raw download columns
'// Date Amount * Ref Description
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
	oImportSheet = oDoc.Sheets.getByIndex(1)
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

	'// remove column 1;
		oImportSheet.Columns.removeByIndex(1,1)

	'// insert 1 columns at column 2 for [Debit]
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right

	'// move column 4 data to column 3
	oMoveRange.StartRow = oRange.StartRow
	oMoveRange.EndRow = oRange.EndRow
	oMoveRange.StartColumn = 4
	oMoveRange.EndColumn = 4
	oMoveRange.Sheet = 1
	oTarget.Sheet = 1
	oTarget.Row = oRange.StartRow
	oTarget.Column = COLDEBIT
	oImportSheet.moveRange(oTarget, oMoveRange)


if 1 = 0 then
'//**********************************************************************************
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
endif
'//**********************************************************************************
	oColumns = oImportSheet.getColumns()
	
'	lCurrRow = lStartRow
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
		
'		iStatus = fRectValsM(oRange)	'// fix up values
		iStatus = fCredValsM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
'		iStatus = fInsRowM(oRange)	'// fix up values
		iStatus = fInsCrRowM(oRange, cnFBChargeCOA)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportFB1 - unprocessed error.")
	GOTO NormalExit

end sub 	'// ImportFB1	10/21/23.
'/**/
'// ImportFB2.bas
'//---------------------------------------------------------------
'// ImportFB2 - Import First Bankcard banking transactions.
'//		10/24/23.	wmk.	05:03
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
'// 10/21/23.	wmk.	adapted from ImportWF for importing 3-column data from
'//				 First Bankcard downloads.
'// 10/24/23.	wmk.	fix debit account to 1020 when payment transaction
'//				 (SetFBAccts2); set Account fields based on Description
'//				 (SetFBAccts2).
'// Legacy mods.
'//	7/3/20.		wmk.	original code.
'// 12/2/29.	wmk.	mod to get download sheet name from ToDo.E3
'// 2/10/22.	wmk.	ErrorHandler message corrected.
'// 11/6/22.	wmk.	SetWFAccounts call added.
'//
'//	Notes.
'// FirstBankcard raw download columns
'// 	Date Amount Description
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
			
End Sub		'// end ImportFB2 	10/24/23.
'/**/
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
'// ImportWF.bas
'//---------------------------------------------------------------
'// ImportWF - Import WellsFargo banking transactions.
'//		11/6/22.	wmk.	20:54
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
'//	7/3/20.		wmk.	original code.
'// 12/2/29.	wmk.	mod to get download sheet name from ToDo.E3
'// 2/10/22.	wmk.	ErrorHandler message corrected.
'// 11/6/22.	wmk.	SetWFAccounts call added.
'//	Notes.
'// Wells Fargo raw download columns
'// Date Description Amount Check# Status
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
			
End Sub		'// end ImportWF 	11/6/22.
'/**/
'// fImportWF.bas
'//---------------------------------------------------------------
'// fImportWF - Import WellsFargo banking transactions.
'//		7/5/20.	wmk.	14:30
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
'//	7/5/20.		wmk.	original code; adapted from fImportChase
'//
'//	Notes.
'// Wells Fargo raw download columns
'// Date Amount * Ref Description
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
'// ImportWF2.bas
'//---------------------------------------------------------------
'// ImportWF2 - Import WellsFargo banking transactions.
'//		5/9/26.	wmk.
'//---------------------------------------------------------------

public sub ImportWF2()

'//	Usage.	macro call or
'//			call ImportWF2()
'//
'// Entry.	user in BankActivity-yyyy.ods spreadsheet.
'//		"ToDo" sheet has pointer to 'Chase Download mm-dd' sheet
'//		'Chase Download mm-dd' sheet contains raw download data from Chase
'//		banking transactions.
'//
'//	Exit. 'WFDownload mm-dd_2' sheet inserted and modfied into double entry
'//		transactions
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 5/9/26.	wmk.	original; adapted from ImportChase.
'//
'//	Notes.
'// Chase raw download columns
'// Date Description Amount Check# Status
'// insert column at 2
'// Date Description [new] Amount Ref
'// Date Description [new] Amount Ref
'// insert column at 4
'// Date Description [new] Amount [new2] Ref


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
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()
	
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
	oRange.StartRow = oRange.StartRow
	lStartRow = oRange.StartRow
	
'// WF raw download columns
'// Date Description Amount Type Balance Ref
'// insert column at 2
'// insert column at 4
	oImportSheet.Columns.insertByIndex(2,1)	'// move amounts over 1 column right
	oImportSheet.Columns.insertByIndex(4,1)	'// insert column for COA account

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

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oMoveRange.EndRow = (2*iBankItemCnt)-1
		SetWFAccounts(oRange)

NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportWF2 - unprocessed error.")
	GoTo NormalExit

NoItems:
	msgBox("ImportWF2 - no banking transactions.")
	GoTo NormalExit
			
End Sub		'// end ImportWF2 	5/9/26.
'/**/
'// InsRow.bas
'//--------------------------------------------------------
'// InsRow - Insert accounting entry row above current row.
'//		wmk. 5/20/20.
'//--------------------------------------------------------

sub InsRow()

'// Entry.	Focus and selection on a cell in desired row to duplicate
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in original E replaced with "1020"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	5/14/20		wmk.	documentation added; column F information duplicated
'// 5/14/20.	wmk.	bug fix to access proper sheet; bug fix centering ref
'//						info; bug fix centering account
'//	5/20/20.	wmk.	move constants to publics
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
'const COLDEBIT=2	'// Debit - column C
'const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
'const COLREF=5		'// Reference - column F
'const MMDDYY=37		'// date format mm/dd/y
'const LJUST=1		'// left-justify HoriJustify
'const CJUST=2		'// center HoriJustify
'const RJUST=0		'// right-justify HoriJustify


'// local variables.
 
Dim Doc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string

'// code.

Doc = ThisComponent
'XRay Doc
oSel = Doc.getCurrentSelection()
oRange = oSel.RangeAddress
'xRay oRange
iSheetIx = oRange.Sheet
oSheet = Doc.Sheets(iSheetIx)
'XRay oSheet

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells
lThisRow = oRange.StartRow
oCellDate = oSheet.getCellByPosition( COLDATE, lThisRow)
oCellTrans = oSheet.getCellByPosition( COLTRANS, lThisRow)
oCellDebit = oSheet.getCellByPosition( COLDEBIT, lThisRow)
oCellCredit = oSheet.getCellByPosition( COLCREDIT, lThisRow)
oCellAcct = oSheet.getCellByPosition( COLACCT, lThisRow)
oCellRef = oSheet.getCellByPosition( COLREF, lThisRow)

'// Object debugging 
'XRay oCellDate
'XRay oCellTrans
'XRay oCellCredit
'XRay oCellAcct
'//----------End debugging------------------

'dDate = oCellDate.getPropertyValue("Value")
oDate = oCellDate.Text
'XRay oDate
sDate = oDate.String
sStyle = oDate.CellStyle
lDateFormat = oDate.NumberFormat

'sTrans = ""
'// Debugging------------------------------------------
'msgbox("Date: "+sDate+CHR(13)+CHR(10)+_
'		"Number Format: "+lDateFormat+CHR(13)+CHR(10)+_
'        "Cell Style: "+sStyle)
'//--------------End debugging-------------------------

'// extract transaction string
oTrans = oCellTrans.Text
'XRay oTrans
sTrans = oTrans.String
sStyle = oTrans.CellStyle

'// extract reference string
oRef = oCellRef.Text
sRef = oRef.String

'// Debugging-----------------------------------
'msgbox("Transaction: "+sTrans+CHR(13)+CHR(10)+_
'        "Cell Style: "+sStyle)
'//---------------End Debugging-----------------

oDebit = oCellDebit.Text
oCredit = oCellCredit.Text
oAcct = oCellAcct.Text
sDebit = oDebit.String
sCredit = oCredit.String
sAcct = oAcct.String

'// Debugging-----------------------------------
'msgbox("Debit: "+sDebit+CHR(13)+CHR(10)+_
'		"Credit: "+sCredit+CHR(13)+CHR(10)+_
'        "Account: "+sAcct)
'//----------End Debugging----------------------

'// get contents of columns 0, 1, 3 and 4 of current selection row
oSheet.Rows.insertByIndex(lThisRow, 1)	'// insert above specified row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4

oSel = Doc.getCurrentSelection()
oRange = oSel.RangeAddress
lStartRow = oRange.StartRow
lStartCol = oRange.StartColumn
sStartCol = fIdxToCol(lStartCol)
lEndRow = oRange.EndRow
lEndCol = oRange.EndColumn
sEndCol = fIdxToCol(lEndCol)
'//----------------------------------------------------------------
'// Debugging messageboxes.
'iStatus = msgbox("After Row inserted..."+CHR(13)+CHR(10)_
'				+"Indexed Selection Address"+CHR(13)+CHR(10)_
'				+"RangeAddress: StartRow = "+lStartRow+CHR(13)+CHR(10)_         
'				+"RangeAddress: StartColumn = "+lStartCol+CHR(13)+CHR(10)_
'				+"RangeAddress: EndRow   = "+lEndRow+CHR(13)+CHR(10)_
'				+"RangeAddress: EndColumn = "+lEndCol)
'iStatus = msgbox("Named Selection Address"+CHR(13)+CHR(10)_
'				+"RangeAddress: StartRow = "+(lStartRow+1)+CHR(13)+CHR(10)_         
'				+"RangeAddress: StartColumn = "+sStartCol+CHR(13)+CHR(10)_
'				+"RangeAddress: EndRow   = "+(lEndRow+1)+CHR(13)+CHR(10)_
'				+"RangeAddress: EndColumn = "+sEndCol)
'//-----------------end Debugging---------------------------------

lThisRow = oRange.StartRow
'//XRay oCellDate
'// set up new cell objects
oCellDateB = oSheet.getCellByPosition( COLDATE, lThisRow)
oCellTransB = oSheet.getCellByPosition( COLTRANS, lThisRow)
oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lThisRow)
oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lThisRow)
oCellAcctB = oSheet.getCellByPosition( COLACCT, lThisRow)
oCellRefB = oSheet.getCellByPosition( COLREF, lThisRow)
'XRay oCellDateB

'// copy date to new row
oCellDateB.setValue(oCellDate.getValue())
oCellDateB.NumberFormat = oDate.NumberFormat

'// duplicate transaction field
oTransB = oCellTransB.Text
oTransB.String = sTrans

'// copy old credit field to new debit field
oCellDebitB.setValue(oCellCredit.getValue())
oCellDebitB.NumberFormat = oCredit.NumberFormat

'// move COA account field to new; replace with 1020
oCellAcctB.setValue(oCellAcct.getValue())
oCellAcctB.HoriJustify = CJUST
oCellAcctB.NumberFormat = oAcct.NumberFormat
oCellAcct.setValue(CHASECHKCOA)
oCellAcct.HoriJustify = CJUST

'// duplicate reference field and center it
'oCellRefB.setValue(oCellRef.getValue())
'oCellRefB.NumberFormat = oCellRef.NumberFormat
oCellRefB.HoriJustify = CJUST
oRefB = oCellRefB.Text
oRefB.String = sRef
oCellRef.HoriJustify = CJUST

end sub '// end InsRow
'/**/
'// MoveToSheet.bas
'//---------------------------------------------------------------
'// MoveToSheet - Jump over to different sheet by sheet name.
'//		4/17/25.	wmk.
'//---------------------------------------------------------------

public sub MoveToSheet(psSheetName As String)

'//	Usage.	macro call or
'//			call MoveToSheet( sSheetName )
'//
'//		sSheetName = name of sheet to move to
'//
'// Entry.	user focused on some sheet in workbook
'//
'//	Exit.	user focus moved to sSheetName in workbook, if exists
'//
'// Calls.	uno Dispatcher.
'//
'//	Modification history.
'//	---------------------
'// 4/17/25.	wmk.	header correction.
'//	3/16/21.	wmk.	original code; cloned from macro recording
'//

'//	constants.

'// local variables.

dim oDoc		As Object		'// ThisComponent
dim oSheets		As Object		'// Sheets() array
dim iSheetIx	As Integer		'// desired sheet index
dim iUnoSheet	As Integer		'// uno sheet number
dim bSheetExists	As Boolean	'// sheet exists flag
dim oSheet		As Object		'// this sheet

	'// code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.Sheets()
	bSheetExists = oSheets.hasByName(psSheetName)
'XRay oSheets
	if bSheetExists then
		oSheet = oSheets.getByName(psSheetName)
		iSheetIx = oSheet.RangeAddress.Sheet

if not true then
	msgbox("Index of target sheet is " + iSheetIx)
	goto NormalExit
endif
		iUnoSheet = iSheetIx + 1	'// add 1 for uno indexing

	else		'// sheet not found
		msgbox("In MoveToSheet: " + psSheetName + " - sheet not found!")
		goto ErrorHandler
	endif

	'// use uno - macro-generated code to jump to desired sheet.

rem ----------------------------------------------------------------------
rem define variables
dim document   as object
dim dispatcher as object
rem ----------------------------------------------------------------------
rem get access to the document
document   = ThisComponent.CurrentController.Frame
dispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

rem ----------------------------------------------------------------------
dim args1(0) as new com.sun.star.beans.PropertyValue
args1(0).Name = "Nr"
'//args1(0).Value = 4			'// PubTerr sheet index
args1(0).Value = iUnoSheet		'// jump to desired sheet
dispatcher.executeDispatch(document, ".uno:JumpToTable", "", 0, args1())

NormalExit:
	exit sub

ErrorHandler:
	msgbox("In MoveToSheet - unprocessed error.")
	GOTO NormalExit

end sub		'// MoveToSheet		4/17/25.
'/**/
'// MyRGB.bas
'//---------------------------------------------------------------
'// MyRGB - Generate color code from RGB values.
'//		wmk. 5/29/20.
'//---------------------------------------------------------------

public Function MyRGB(piR As Integer, piG As Integer, piB As Integer) as Long

'//	Usage.	lColorValue = MyRGB(iRed, iGreen, iBlue)
'//
'//			iRed = red component (0..255)
'//			iGreen = green component (0..255)
'//			iBlue = blue component (0..255)
'//
'//	Exit.	lColorValue = assembled color components shifted into
'//					a 24-bit value with red as left 8, green as next 8
'//					blue as lower 8 bits
'//
'//	Modification history.
'//	---------------------
'//	5/29/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
dim lRetValue As Long
dim bBadColor As Boolean
dim lRed As Long
dim lGreen As Long
dim lBlue As Long

	'// code.
	
	lRetValue = -1			'// white returned if any parameter error
	
	bBadColor = (piR > 255) OR (piG > 255) OR (piB > 255)_
		OR (piR < 0) OR (piG < 0) OR (piB < 0)
		
	if NOT bBadColor then
	
		lRed = piR * 2^8		'// red value shifted into place
		lGreen = piG * 2^16	'// green value shifted into place
		lBlue = piB			'// blue value shifted into place
		lRetValue = lRed + lGreen + lBlue
		
	endif
		
	MyRGB = lRetValue

end function 	'// end MyRGB
'/**/
'// RectVals.bas
'//--------------------------------------------------------
'// RectVals - Rectify values from bank download.
'//		wmk.	5/20/20.
'//--------------------------------------------------------

sub RectVals()

'//	Usage.	macro RectVals call or
'//			call RectVals
'//
'// Entry.	user has selected a cell/cells within a row
'//			row contains raw bank download data (see below)
'//
'//	Exit.	row data updated to match General Ledger row
'//			in accounting spreadsheet (see below)
'//	
'// Modification History.
'//	---------------------
'//	5/14/20.	wmk.	original code
'//	5/15/20.	wmk.	documentation; date field conversion added
'// 5/20/20.	wmk.	constants moved to publics
'//
'// Notes. Bank download has data in the following
'//	columns:
'//
'//	Date Description Debit Credit Account Ref
'//
'// if Credit column is negative, switch sign and leave in place
'//   else	switch sign and move to debit column
'//	set Debit and Credit number formats to x,xxx.00;(x,xxx.00)
'//	  which is number 118 in this sheet
'// the Ref column is centered
'// the Date column is changed from pure text "mm/dd/yyyy" to an
'//	  actual date value and right-justified


'// column index values and formatting.
'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
'const COLDEBIT=2	'// Debit - column C
'const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
'const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy							'// mod051520
'const LJUST=1		'// left-justify HoriJustify						'// mod051520
'const CJUST=2		'// center HoriJustify								'// mod051520
'const RJUST=0		'// right-justify HoriJustify						'// mod051520


'// local variables.
 
Dim Doc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oCreditT as object		'// .Text field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

dim dCredit as double
'dim sCredit as String

'// code.

	Doc = ThisComponent
'XRay Doc
	oSel = Doc.getCurrentSelection()
	oRange = oSel.RangeAddress
'xRay oRange
	iSheetIx = oRange.Sheet
	oSheet = Doc.Sheets(iSheetIx)
'XRay oSheet

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells
	lThisRow = oRange.StartRow

'//--------------Debugging-------------------------
'msgbox("Current row: "+lThisRow)
'//--------------end Debugging---------------------

	oCellDate = oSheet.getCellByPosition( COLDATE, lThisRow)
	oCellTrans = oSheet.getCellByPosition( COLTRANS, lThisRow)
	oCellDebit = oSheet.getCellByPosition( COLDEBIT, lThisRow)
	oCellCredit = oSheet.getCellByPosition( COLCREDIT, lThisRow)
	oCellAcct = oSheet.getCellByPosition( COLACCT, lThisRow)
	oCellRef = oSheet.getCellByPosition( COLREF, lThisRow)

	'// extract and fix up date field								'//	mod051520
	oDate= oCellDate.Text			'// grab date field 			'//	mod051520
	sDate = oDate.String											'//	mod051520
	oDate.Value = DateValue(sDate)									'//	mod051520
	oDate.NumberFormat =  MMDDYY	'// mm/dd/yy format				'//	mod051520
	oCellDate.HoriJustify = RJUST	'// right-justify date			'//	mod051520

	'// extract credit field properties Text and Value
'XRay oCellCredit
	oCreditT = oCellCredit.Text
	sCredit = oCreditT.String
	dCredit = oCellCredit.getValue()

'//--------------Debugging-------------------------
'XRay oCredit
'msgbox("Credit field: "+dCredit+CHR(13)+CHR(10)_
'		+"Credit string: "+sCredit
'XRay oCreditT
'XRay oCreditT.Text
'//--------------end Debugging---------------------

	if dCredit < 0 then
		oCellCredit.setValue(-dCredit)
	else
		oCellDebit.setValue(dCredit)	'// move credit to debit
		oCreditT.String = ""
	endif

	oCellCredit.NumberFormat = DEC2
	oCellDebit.NumberFormat = DEC2

end sub		'// end RectVals
'/**/
'// RowColEx.bas
'//----------------------------------------------
'// RowColEx - row/column examples.
'//----------------------------------------------
public sub RowColEx 

'// declarations.
Dim Doc As Object
Dim Sheet As Object
Dim Row As Object
Dim Col As Object
Dim I As Integer
const NROWS=3 	'// preset row processing count


'// code.
Doc = ThisComponent
Sheet = Doc.Sheets(0)
 
For I = 0 To NROWS-1
   Row = Sheet.Rows(I)
   Row.OptimalHeight = True
Next I
 
Col = Sheet.Columns(1)
Col.IsVisible = False

end sub		'// end RowColEx sub
'/**/
'// RunCOADlg.bas
'//---------------------------------------------------------------
'// RunCOADlg - Run COA Dialog.
'//		7/5/20.	wmk.	15:00
'//---------------------------------------------------------------

public sub RunCOADlg()

'//	Usage.	macro call or
'//			call RunCOADialog()
'//
'// Entry.	Button click in dialog box		
'//			puoCOADialog = declared object for COA dialog
'//			puoCOAListBox = list box object
'//			puoSelectBtn = declared object for <Select> button
'//			pusCOASelected = reserved for COA string selected
'//			current Component has sheet "Chart of Accounts" with COA table
'//			BadAss library exists
'//
'//	Exit.	msgBox message displayed
'//			pusCOASelected = COA selected
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	6/13/20.	wmk.	original code
'//	6/14/20.	wmk.	call LoadCOAs and run form added; code
'//						modified to use puoCOADialog object
'//	6/15/20.	wmk.	name of COA list dialog changed; conbtrols
'//						labeled as SelectButton, CancelButton
'//	7/5/20.		wmk.	Entry dependencies updated
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
'dim oListBox As com.sun.star.awt.UnoControlListBox
dim oListBox As Object

Dim Dlg As Object
dim iCOACount As Integer

'// code.
	ON ERROR GOTO ErrorHandler
	BasicLibraries.LoadLibrary("Standard")
	GlobalScope.BasicLibraries.LoadLibrary("BadAss")

'// Initialize COA Dialog
	puoCOADialog = CreateUnoDialog(GlobalScope.DialogLibraries.BadAss.COADialog)
	puoCOAListBox =puoCOADialog.getControl("COAList")
	puoCOASelectBtn = puoCOADialog.getControl("SelectBtn")
	puoCOASelectBtn.Model.Enabled = false			'// disable button until user selects item
	iCOACount = LoadCOAs()
	puoCOAListBox.addItems(pusCOAList, 0)

	Select Case puoCOADialog.Execute()
	Case 2		'// Select clicked
		msgBox("Select clicked in Chart of Accounts")
	Case 0		'// Cancel
		pusCOASelected = ""		'// since cancel, Execute() event skipped
		msgBox("Cancel or FormClose clicked")
	Case else
		msgBox("unevaluated dialog return")
	End Select
	msgBox("In Module2/F" + CHR(13)+CHR(10) _
    	    + "'"+pusCOASelected+"'" + " selected")
	puoCOAListBox.dispose()

NormalExit:
	exit sub
	
ErrorHandler:
	msgBox("RunCOADlg - unprocessed error.")
	GoTo NormalExit
	
end sub		'// end RunCOADlg	7/5/20
'/**/
'// SelectActiveRows.bas
'//---------------------------------------------------------------
'// SelectActiveRows - Select active rows containing data.
'//		8/31/20.	wmk.
'//---------------------------------------------------------------

public sub SelectActiveRows()

'//	Usage.	macro call or
'//			call SelectActiveRows()
'//
'// Entry.	user in a spreadsheet with data in column "A", starting
'//			in cell $A$6
'//
'//	Exit.	cells $A$6 througn $A$n selected as though user highlighted
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.	wmk.	original code
'//
'//	Notes. SelectActiveRows will loop starting at $A$6 until a row is 
'// found with no data in column A
'//

'// local variables.
dim oDocument   as object
dim oDispatcher as object

Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim oCell		As Object		'// current scan cell

'//	code.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")


	'// move to cell $A$6
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$A$6"

	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	'// loop looking ahead and advancing until empty cell found
	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "By"
	args2(0).Value = 1

	bMoreRows = true
	lCurrRow = 5		'// current row index at A6
	do while bMoreRows
		lCurrRow = lCurrRow + 1
		oCell = oSheet.getCellByPosition(0, lCurrRow)
		bMoreRows = (len(oCell.String) > 0)
		if bMoreRows then
			oDispatcher.executeDispatch(oDocument, ".uno:GoDownSel", "", 0, args2())
		endif	'// end next row has data conditional
	loop

end sub		'// end SelectActiveRows	8/31/20
'/**/
'// SetAmexAccts.bas
'//---------------------------------------------------------------
'// SetAmexAccts - Set missing COAs in Amex transactions.
'//		1/3/26.	wmk.	07:52
'//---------------------------------------------------------------

public sub SetAmexAccts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetAmexAccts(oTransRange)
'//
'// Entry.	User in Amex transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 1/3/25.		wmk.	dead code sections removed; check for 'eck charges and
'// 1/3/25.		 set 'Autopay account accordingly.
'// 12/31/25.	wmk.	original; adapted from SetFBAccts2.
'//
'//	Notes. The Amex .csv transaction download only has
'// 3 columns. There is no "reference" field in these new downloads, so the
'// Description field is used to set the COA.
'//
'// The nAcctVal array values are set using the numbers from the Chart of
'// Accounts sheet strings. These are 'hard-coded' here (but could theoretically
'// be preset into a module-wide array by reading the COA sheet). Since each
'// type of bank download has its own matching strings that may not hit all
'// COAs, it is simpler (and maybe cleaner) to just hard-code the arrays for
'// each type of bank download. (e.g. SetWFAccts, SetSWAccts, etc.)
'//

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F

'// local predefined arrays.
const nDiners=19	'// max diners index
Dim sDiners(19)		As String	'// array of restaurant names
 sDiners(0) = "BREAKFAST"
 sDiners(1) = "BURGER KING"
 sDiners(2) = "BOGEY'S"
 sDiners(3) = "CAFE"
 sDiners(4) = "CARRABBAS"
 sDiners(5) = "CRACKER BARREL"
 sDiners(6) = "ARBY S"
 sDiners(7) = "Asaro's"
 sDiners(8) = "CULVERS"
 sDiners(9) = "DUNKIN"
 sDiners(10) = "EATERY"
 sDiners(11) = "MCDONALDS"
 sDiners(12) = "PERKINS"
 sDiners(13) = "RESTAU"
 sDiners(14) = "Subway"
 sDiners(15) = "STEAK-N-SHAKE"
 sDiners(16) = "TACO BELL"
 sDiners(17) = "WAFFLE HOUSE"
 sDiners(18) = "YODERS"
 sDiners(19) = "8TH & ROAST"


'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim nAccount		As Integer		'// anchor account number
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text
dim nAutopayCOA		As Integer		'// autopay coa numer

'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

if ( 1=0 ) then
	'// stub.
	GOTO NormalReturn
endif

	'// initialize matching arrays.
const	cnMatchCnt = 3
	dim sMatchStr(cnMatchCnt)	As String	'// array of matching strings
	dim nAcctVal(cnMatchCnt)	As Integer	'// array of account values
	sMatchStr(0) = "Interest"			'// 4200
	nAcctVal(0) = 4200
	sMatchStr(1) = "Autopay"			'// 1020
	nAcctVal(1) = 1020
	sMatchStr(2) =  "Online payment"	'// 1020
	nAcctVal(2) =  1020
	sMatchStr(3) =  "Late fee"			'// 4300
	nAcctVal(3) =  4300
	'// unused entries..
if ( 1=0 ) then
	sMatchStr(4) =  "Publix"			'// 4000
	nAcctVal(4) =  4000
	sMatchStr(5) =  "Sprouts"			'// 4000
	nAcctVal(5) =  4000
	sMatchStr(6) =  "Exxon"				'// 4032
	nAcctVal(6) =  4031
	sMatchStr(7) =  "Firehouse"			'// 4012
	nAcctVal(7) =  4012
	sMatchStr(8) =  "Aldi"				'// 4053
	nAcctVal(8) =  4053
	sMatchStr(9) =  "Bonefish"			'// 4012
	nAcctVal(9) =  4012
	sMatchStr(10) =  "Loti"				'// 4010
	nAcctVal(10) =  4010
endif

	'// special-case "Autopay" for 'eck'.
	'// find first non-empty COA field and check for cnAXeckChargeCOA.
	for li = 0 to oRange.EndRow
	  oCellAcct = oSheet.getCellByPosition(COLACCT, li)

	  if len(oCellAcct.String) > 0 then
	    nAccount = int(oCellAcct.String)
		if(nAccount = cnAXeckChargeCOA) then
		  nAutoPayCOA = 1120
		else
		  nAutoPayCOA = 1020
		endif	'// end 'eck conditional
		
		exit for
	  endif
	next li

	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
	  oCellAcct = oSheet.getCellByPosition(COLACCT, li)
	  oCellRef = oSheet.getCellByPosition(COLREF, li)
	  if len(oCellAcct.String) = 0 then
	    sRef = oCellRef.String
	    oCellDesc = oSheet.getCellByPosition(COLDESC, li)
	    sDesc = oCellDesc.String

  	  '// attempt match on description field.
  	  nMatch = -1          
	  for ix = 0 to cnMatchCnt
        if instr(sDesc,sMatchStr(ix)) > 0 then
          nMatch = ix 
        endif

		if nMatch >= 0 then
		
		  '// special-case nAcctVal(nMatch) == 1020.
		  dim isPayment	As boolean
		  isPayment =(strcomp(sMatchStr(nMatch),"Autopay") = 0)
		  isPayment = isPayment OR (strcomp(sMatchStr(nMatch),"Online payment") = 0)
		  if isPayment then
		    oCellAcct.SetValue(nAutoPayCOA)
		  else
		    oCellAcct.SetValue(nAcctVal(nMatch))
		  endif
		  exit for
		  
		endif	'// end matched

      next ix
      
      endif		'// end 0-length account string

	next li		'// next entry row
	GOTO NormalReturn

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetAmexAccts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetAmexAccts	1/3/26.
'/**/'// SetAmexAccts2.bas
'/**/'// SetAmexAccts2.bas
'/**/'// SetAmexAccts2.bas
'/**/'// SetAmexAccts2.bas
'/**/'// SetAmexAccts2.bas
'// SetBOAAccounts.bas
'//---------------------------------------------------------------
'// SetBOAAccounts - Set missing COAs in BOA transactions.
'//		12/30/25.	wmk.
'//---------------------------------------------------------------

public sub SetBOAAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetSWAccounts(oTransRange)
'//
'// Entry.	User in SW transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/30/25.	wmk.	add Firehouse, Aldi, Bonefish, Loti to lists.
'// 11/18/25.	wmk.	bug fix, remove superfluous oCellAcct.setvalue;
'// 11/13/25.	 add 'Publix, 'Sprouts, 'Exxon to match list.
'//	12/17/25.	wmk.	original; adapted from SetFBAccounts.
'//
'//	Notes. The "description" field for each transaction has a
'// text description from the download. Known descriptions are:
'//		edeposit, Fpl, 1st bankcard,co util, amazon, ballards,
'//		prime video, Ssa, mortgage, gulfmed, fblue, cash deposit,
'//		greensky, credit crd epay
'//

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F
const COLDEBIT = 2
const COLCRED = 3

'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim oCellDebit		As Object		'// current debit cell
dim oCellCredit		As Object		'// current credit cell
dim oTargetCell		As Object		'// cell to set ref in
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text

'//	code.
	ON ERROR GOTO ErrorHandler
'	msgbox( "SetBOAAccounts stubbed needing modification.")
'	exit sub

	'// initialize matching arrays.
const	cnMatchCnt = 10
	dim sMatchStr(cnMatchCnt)	As String	'// array of matching strings
	dim nAcctVal(cnMatchCnt)	As Integer	'// array of account values
	sMatchStr(0) = "mobile payment"		'// 1020
	nAcctVal(0) = 1020
	sMatchStr(1) = "Sarasota co"			'// 4050
	nAcctVal(1) = 4050
	sMatchStr(2) =  "Mcdonalds"			'// 4012
	nAcctVal(2) =  4012
	sMatchStr(3) =  "Bob evans"			'// 4012
	nAcctVal(3) =  4012
	sMatchStr(4) =  "Publix"			'// 4000
	nAcctVal(4) =  4000
	sMatchStr(5) =  "Sprouts"			'// 4000
	nAcctVal(5) =  4000
	sMatchStr(6) =  "Exxon"				'// 4032
	nAcctVal(6) =  4031
	sMatchStr(7) =  "Firehouse"			'// 4012
	nAcctVal(7) =  4012
	sMatchStr(8) =  "Aldi"				'// 4053
	nAcctVal(8) =  4053
	sMatchStr(9) =  "Bonefish"			'// 4012
	nAcctVal(9) =  4012
	sMatchStr(10) =  "Loti"				'// 4010
	nAcctVal(10) =  4010

if( 1=0 )then
	sMatchStr(0) = "lowes"					'// 4052
	nAcctVal(0) = 4052
	sMatchStr(1) =  "o'reilly"				'// 4030
	nAcctVal(1) = 4030
	sMatchStr(2) =  "wal-mart"				'// 4055
	nAcctVal(2) = 4055
	sMatchStr(3) =  "dunkin"				'// 4012
	nAcctVal(3) = 4012
	sMatchStr(4) =  "Burger king"			'// 4012
	nAcctVal(4) = 4012
	sMatchStr(5) =  "skillets"				'// 4012
	nAcctVal(5) = 4012
	sMatchStr(6) = "applebee's"				'// 4012
	nAcctVal(6) = 4012
	sMatchStr(7) =  "bogey's"				'// 4012
	nAcctVal(7) =  4012
	sMatchStr(8) =  "cracker barrel"		'// 4012
	nAcctVal(8) =  4012
	sMatchStr(9) =  "culvers"				'// 4012
	nAcctVal(9) =  4012
	sMatchStr(10) =  "perkins"				'// 4012
	nAcctVal(10) =  4012
	sMatchStr(11) =  "papa john's"			'// 4012
	nAcctVal(11) =  4012
	sMatchStr(13) =  "marcos"				'// 4012
	nAcctVal(13) =  4012
	sMatchStr(14) = "country hound"			'// 4012
	nAcctVal(14) =  4012
	sMatchStr(15) = "dairy queen"			'// 4012
	nAcctVal(15) =  4012
	sMatchStr(16) = "first watch"			'// 4012
	nAcctVal(16) =  4012
	sMatchStr(17) = "thank you - web"		'// 1020
	nAcctVal(17) =  1020
	sMatchStr(18) = "purchase interest"		'// 4200
	nAcctVal(18) =  4200
	sMatchStr(19) = "office depot"			'// 4070
	nAcctVal(19) =  4070
	sMatchStr(20) = "sunoco"				'// 4030
	nAcctVal(20) =  4030
	sMatchStr(21) = "southwest"				'// 4600
	nAcctVal(21) =  4600
	sMatchStr(22) = "greyhound"				'// 4800
	nAcctVal(22) =  4800
	sMatchStr(23) = "usps"					'// 4070
	nAcctVal(23) =  4070
	sMatchStr(24) = "Late fee"				'// 4300
	nAcctVal(24) =  4300
	sMatchStr(25) = "Circle k"				'// 4031
	nAcctVal(25) =  4031
	sMatchStr(26) = "Citizens premium"		'// 4090
	nAcctVal(26) =  4090
	sMatchStr(27) = "Amazon prime"			'// 4070
	nAcctVal(27) =  4070
	sMatchStr(28) = "Wawa"					'// 4031
	nAcctVal(29) = 4050
	sMatchStr(30) = "Allina"				'// 4056
	nAcctVal(30) = 4056
endif	'// end 1==0

	dim nMatch		As Integer
	dim	ix			As Integer
	'// set up sheet object.
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
	  oCellAcct = oSheet.getCellByPosition(COLACCT, li)
	  oCellRef = oSheet.getCellByPosition(COLREF, li)
	  if len(oCellAcct.String) = 0 then
	    sRef = oCellRef.String
	    oCellDesc = oSheet.getCellByPosition(COLDESC, li)
	    sDesc = oCellDesc.String

  	  '// attempt match on description field.
  	  nMatch = -1          
	  for ix = 0 to cnMatchCnt
        if instr(sDesc,sMatchStr(ix)) > 0 then
          nMatch = ix 
        endif

		if nMatch >= 0 then
		  oCellAcct.SetValue(nAcctVal(nMatch))
		endif

      next ix
      
      endif		'// end 0-length account string

	next li		'// next entry row

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetBOAAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetBOAAccounts	12/30/25.
'/**/
'// SetCBRefWidth.bas
'//---------------------------------------------------------------
'// SetCBRefWidth - Set column width on CB reference column.
'//		10/28/23.	wmk.	06:58
'//---------------------------------------------------------------

public sub SetCBRefWidth()

'//	Usage.	macro call or
'//			call SetCBRefWidth()
'//
'// Entry.	User in CB import sheet
'//
'//	Exit.	column F width set to 0.8" (1702)
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
dim oDocument   as object
dim oDispatcher as object

	'// code.
	ON ERROR GOTO ErrHandler
	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

	'// set column width for F to 0.80" (2032)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$F$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "ColumnWidth"
	args2(0).Value = 3000		'// was 2032
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

NormalExit:
	exit sub

ErrHandler:
	msgbox( "In SetCBRefWidth - unprocessed error.")
	GOTO NormalExit

end sub		'// end SetCBRefWidth	10/28.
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
'// SetFBAccounts.bas
'//---------------------------------------------------------------
'// SetFBAccounts - Set missing COAs in FB transactions.
'//		11/20/22.	wmk.	11:36
'//---------------------------------------------------------------

public sub SetFBAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetFBAccounts(oTransRange)
'//
'// Entry.	User in FB transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	10/26/22.	wmk.	original code.
'// 11/20/22.	wmk.	unmatched or empty reference fields mapped to
'//				 account 2040 (Accounts Payable).	
'//
'//	Notes. The "reference" field for each transaction has a
'// text description from the download. Known descriptions are:
'//		Automotive, Everyday Spending, Merchandise, Other, Restaurants,
'//		Travel, Uncategorized
'//

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F

'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text

'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)
	
	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
		oCellAcct = oSheet.getCellByPosition(COLACCT, li)
		oCellRef = oSheet.getCellByPosition(COLREF, li)
		if len(oCellAcct.String) = 0 then
		  sRef = oCellRef.String
		  oCellDesc = oSheet.getCellByPosition(COLDESC, li)
		  sDesc = oCellDesc.String
		  select case sRef
		  case "Automotive"
			oCellAcct.SetValue(4030)
		  case "Everyday Spending"
		  	'// 7-eleven, Shell, Aldi 4000, Pubix 4000, Wal-mart 4055, Love s 4030, Exxonmobil 4030
		  	'// Chevron 4030, Sunoco 4030
		  	if (instr(sDesc,"7-eleven") + instr(sDesc,"Shell")_
		  	 + instr(sDesc,"Exxon") + instr(sDesc,"Chevron")_
		  	 + instr(sDesc,"Sunoco") + instr(sDesc,"Love s")) > 0 then
		  	  oCellAcct.SetValue(4030)
		  	endif
		  	if instr(1,oCellDesc.String,"Aldi") + instr(1,oCellDesc.String,"Publix") > 0 then
		  	  oCellAcct.SetValue(4000)
		  	endif
		  	if instr(1,oCellDesc.String,"Wal-mart") > 0 then
		  	  oCellAcct.SetValue(4055)
		  	endif
		  case "Merchandise"
		    '// desc = Lowes 4052
		    if instr(1,oCellDesc.String,"Lowes") > 0 then
			  oCellAcct.SetValue(4052)
		    endif
		  case "Other"
		    '// desc = Zoom 4070
		    if instr(1,oCellDesc.String,"Zoom") > 0 then
			  oCellAcct.SetValue(4070)
		    endif
		  case "Restaurants"
		    oCellAcct.SetValue(4012)
		  case "Travel"
		  	'// desc= Greyhound 4800, Southwes 4600, Sunctryair 4600. [hotel] 4700
		  	if instr(1,oCellDesc.String,"Southwe")_
		  	 + instr(1,oCellDesc.String,"Sunctryair") > 0 then
			  oCellAcct.SetValue(4600)
		  	elseif instr(1,oCellDesc.String,"Greyhound") >  0 then
			  oCellAcct.SetValue(4800)
			else
			  oCellAcct.SetValue(4700)
		  	endif
		  case "Uncategorized"
		    '// desc= payment 1020
		    if instr(1,oCellDesc.String,"payment") > 0 then
			  oCellAcct.SetValue(1020)
		    endif
		  case else
		  	  oCellAcct.SetValue(2040)		'// Accounts Payable
		  end select
		endif
	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetFBAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetFBAccounts	11/20/22.
'/**/
'// SetFBAccts2.bas
'//---------------------------------------------------------------
'// SetFBAccts2 - Set missing COAs in FB transactions.
'//		10/24/23.	wmk.	05:24
'//---------------------------------------------------------------

public sub SetFBAccts2(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetFBAccts2(oTransRange)
'//
'// Entry.	User in FB transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 10/24/23.	wmk.	original code; adapted from SetFBAccounts.
'// Legacy mods.
'//	10/26/22.	wmk.	original code.
'// 11/20/22.	wmk.	unmatched or empty reference fields mapped to
'//				 account 2040 (Accounts Payable).	
'//
'//	Notes. A new download format now comes from the FB site that only has
'// 3 columns. There is no "reference" field in these new downloads, so the
'// Description field is used to set the COA. See SetFBAccounts for the old
'// format and method.

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F

'// local predefined arrays.
const nDiners=19	'// max diners index
Dim sDiners(19)		As String	'// array of restaurant names
 sDiners(0) = "BREAKFAST"
 sDiners(1) = "BURGER KING"
 sDiners(2) = "BOGEY'S"
 sDiners(3) = "CAFE"
 sDiners(4) = "CARRABBAS"
 sDiners(5) = "CRACKER BARREL"
 sDiners(6) = "ARBY S"
 sDiners(7) = "Asaro's"
 sDiners(8) = "CULVERS"
 sDiners(9) = "DUNKIN"
 sDiners(10) = "EATERY"
 sDiners(11) = "MCDONALDS"
 sDiners(12) = "PERKINS"
 sDiners(13) = "RESTAU"
 sDiners(14) = "Subway"
 sDiners(15) = "STEAK-N-SHAKE"
 sDiners(16) = "TACO BELL"
 sDiners(17) = "WAFFLE HOUSE"
 sDiners(18) = "YODERS"
 sDiners(19) = "8TH & ROAST"


'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text

'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)
	
	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
		oCellAcct = oSheet.getCellByPosition(COLACCT, li)
		oCellRef = oSheet.getCellByPosition(COLREF, li)
		if len(oCellAcct.String) = 0 then
		  oCellDesc = oSheet.getCellByPosition(COLDESC, li)
		  sDesc = oCellDesc.String

if 1 = 0 then
'//----------------------------------------------------------
'// old code using sRef string
		  sRef = oCellRef.String
		  select case sRef
		  case "Automotive"
			oCellAcct.SetValue(4030)
		  case "Everyday Spending"
		  	'// 7-eleven, Shell, Aldi 4000, Pubix 4000, Wal-mart 4055, Love s 4030, Exxonmobil 4030
		  	'// Chevron 4030, Sunoco 4030
		  	if (instr(sDesc,"7-eleven") + instr(sDesc,"Shell")_
		  	 + instr(sDesc,"Exxon") + instr(sDesc,"Chevron")_
		  	 + instr(sDesc,"Sunoco") + instr(sDesc,"Love s")) > 0 then
		  	  oCellAcct.SetValue(4030)
		  	endif
		  	if instr(1,oCellDesc.String,"Aldi") + instr(1,oCellDesc.String,"Publix") > 0 then
		  	  oCellAcct.SetValue(4000)
		  	endif
		  	if instr(1,oCellDesc.String,"Wal-mart") > 0 then
		  	  oCellAcct.SetValue(4055)
		  	endif
		  case "Merchandise"
		    '// desc = Lowes 4052
		    if instr(1,oCellDesc.String,"Lowes") > 0 then
			  oCellAcct.SetValue(4052)
		    endif
		  case "Other"
		    '// desc = Zoom 4070
		    if instr(1,oCellDesc.String,"Zoom") > 0 then
			  oCellAcct.SetValue(4070)
		    endif
		  case "Restaurants"
		    oCellAcct.SetValue(4012)
		  case "Travel"
		  	'// desc= Greyhound 4800, Southwes 4600, Sunctryair 4600. [hotel] 4700
		  	if instr(1,oCellDesc.String,"Southwe")_
		  	 + instr(1,oCellDesc.String,"Sunctryair") > 0 then
			  oCellAcct.SetValue(4600)
		  	elseif instr(1,oCellDesc.String,"Greyhound") >  0 then
			  oCellAcct.SetValue(4800)
			else
			  oCellAcct.SetValue(4700)
		  	endif
		  case "Uncategorized"
		    '// desc= payment 1020
		    if instr(1,oCellDesc.String,"payment") > 0 then
			  oCellAcct.SetValue(1020)
		    endif
		  case else
		  	  oCellAcct.SetValue(2040)		'// Accounts Payable
		  end select
'//-------------end old code-----------------------------------
endif		'// 1=0 conditional

		  '// known "everyday spending" descriptions
		  	'// 7-eleven, Shell, Aldi 4000, Pubix 4000, Wal-mart 4055, Love s 4030, Exxonmobil 4030
		  	'// Chevron 4030, Sunoco 4030
		  	if (instr(sDesc,"7-eleven") + instr(sDesc,"Shell")_
		  	 + instr(sDesc,"Exxon") + instr(sDesc,"Chevron")_
		  	 + instr(sDesc,"Sunoco") + instr(sDesc,"Love s")) > 0 then
		  	  oCellAcct.SetValue(4030)
		  	endif
		  	if instr(1,oCellDesc.String,"Aldi") + instr(1,oCellDesc.String,"Publix") > 0 then
		  	  oCellAcct.SetValue(4000)
		  	endif
		  	if instr(1,oCellDesc.String,"Wal-mart") > 0 then
		  	  oCellAcct.SetValue(4055)
		  	endif

		  '// known "Merchandise" descriptions
		    '// desc = Lowes 4052
		    if instr(1,oCellDesc.String,"Lowes") > 0 then
			  oCellAcct.SetValue(4052)
		    endif

		  '// known "Other" descriptions
		    '// desc = Zoom 4070
		    if instr(1,oCellDesc.String,"Zoom") > 0 then
			  oCellAcct.SetValue(4070)
		    endif

		  '//known "Travel" descriptions
		  	'// desc= Greyhound 4800, Southwes 4600, Sunctryair 4600. [hotel] 4700
		  	if instr(1,oCellDesc.String,"Southwe")_
		  	 + instr(1,oCellDesc.String,"Sunctryair") > 0 then
			  oCellAcct.SetValue(4600)
		  	elseif instr(1,oCellDesc.String,"Greyhound") >  0 then
			  oCellAcct.SetValue(4800)
		  	endif

		  '// known "Restaurants
			for i = 0 to nDiners
			 if instr(1,oCellDesc.String,sDiners(i)) > 0 then
			  oCellAcct.SetValue(4012)
			 endif
			next i

		  '// desc= payment 1020
		    if instr(1,oCellDesc.String,"payment") > 0 then
			  oCellAcct.SetValue(1020)
		    endif
		endif	'// length(account string) = 0 conditional

	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetFBAccts2 - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetFBAccts2	10/24/23.
'/**/
'// SetSWAccounts.bas
'//---------------------------------------------------------------
'// SetSWAccounts - Set missing COAs in FB transactions.
'//		12/13/25.	wmk.
'//---------------------------------------------------------------

public sub SetSWAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetSWAccounts(oTransRange)
'//
'// Entry.	User in SW transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/13/25.	wmk.	add "Allina" (4056), "Automatic payment" (2020) to lists.
'// 7/29/25.	wmk.	add "Sarasota co" (4050) to match lists
'// 4/21/25.	wmk.	add "Late fee", "Circle k", "Citizens premium", Amazon prime"
'// 4/21/25.	 "Wawa" to lists.
'// 11/11/22.	wmk.	account for misplaced ref field on import.
'//	11/8/22.	wmk.	original code; adapted from SetWFAccounts.
'//
'//	Notes. The "description" field for each transaction has a
'// text description from the download. Known descriptions are:
'//		edeposit, Fpl, 1st bankcard,co util, amazon, ballards,
'//		prime video, Ssa, mortgage, gulfmed, fblue, cash deposit,
'//		greensky, credit crd epay
'//

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F
const COLDEBIT = 2
const COLCRED = 3

'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim oCellDebit		As Object		'// current debit cell
dim oCellCredit		As Object		'// current credit cell
dim oTargetCell		As Object		'// cell to set ref in
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text

'//	code.
	ON ERROR GOTO ErrorHandler

	'// initialize matching arrays.
	dim sMatchStr(31)	As String	'// array of matching strings
	dim nAcctVal(31)	As Integer	'// array of account values
	sMatchStr(0) = "lowes"					'// 4052
	nAcctVal(0) = 4052
	sMatchStr(1) =  "o'reilly"				'// 4030
	nAcctVal(1) = 4030
	sMatchStr(2) =  "wal-mart"				'// 4055
	nAcctVal(2) = 4055
	sMatchStr(3) =  "dunkin"				'// 4012
	nAcctVal(3) = 4012
	sMatchStr(4) =  "Burger king"			'// 4012
	nAcctVal(4) = 4012
	sMatchStr(5) =  "skillets"				'// 4012
	nAcctVal(5) = 4012
	sMatchStr(6) = "applebee's"				'// 4012
	nAcctVal(6) = 4012
	sMatchStr(7) =  "bogey's"				'// 4012
	nAcctVal(7) =  4012
	sMatchStr(8) =  "cracker barrel"		'// 4012
	nAcctVal(8) =  4012
	sMatchStr(9) =  "culvers"				'// 4012
	nAcctVal(9) =  4012
	sMatchStr(10) =  "perkins"				'// 4012
	nAcctVal(10) =  4012
	sMatchStr(11) =  "papa john's"			'// 4012
	nAcctVal(11) =  4012
	sMatchStr(12) =  "mcdonald's"			'// 4012
	nAcctVal(12) =  4012
	sMatchStr(13) =  "marcos"				'// 4012
	nAcctVal(13) =  4012
	sMatchStr(14) = "country hound"			'// 4012
	nAcctVal(14) =  4012
	sMatchStr(15) = "dairy queen"			'// 4012
	nAcctVal(15) =  4012
	sMatchStr(16) = "first watch"			'// 4012
	nAcctVal(16) =  4012
	sMatchStr(17) = "thank you - web"		'// 1020
	nAcctVal(17) =  1020
	sMatchStr(18) = "purchase interest"		'// 4200
	nAcctVal(18) =  4200
	sMatchStr(19) = "office depot"			'// 4070
	nAcctVal(19) =  4070
	sMatchStr(20) = "sunoco"				'// 4030
	nAcctVal(20) =  4030
	sMatchStr(21) = "southwest"				'// 4600
	nAcctVal(21) =  4600
	sMatchStr(22) = "greyhound"				'// 4800
	nAcctVal(22) =  4800
	sMatchStr(23) = "usps"					'// 4070
	nAcctVal(23) =  4070
	sMatchStr(24) = "Late fee"				'// 4300
	nAcctVal(24) =  4300
	sMatchStr(25) = "Circle k"				'// 4031
	nAcctVal(25) =  4031
	sMatchStr(26) = "Citizens premium"		'// 4090
	nAcctVal(26) =  4090
	sMatchStr(27) = "Amazon prime"			'// 4070
	nAcctVal(27) =  4070
	sMatchStr(28) = "Wawa"					'// 4031
	nAcctVal(28) =  4031
	sMatchStr(29) = "Sarasota co"			'// 4050
	nAcctVal(29) = 4050
	sMatchStr(30) = "Allina"				'// 4056
	nAcctVal(30) = 4056
	sMatchStr(31) = "Automatic payment"		'// 1020
	nAcctVal(31) = 1020

	dim nMatchCnt 	As Integer
	dim nMatch		As Integer
	dim	ix			As Integer
	nMatchCnt = 31
	'// set up sheet object.
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// loop on sheet row data setting empty Ref fields.
	for li = 0 to oRange.EndRow
		oCellRef = oSheet.getCellByPosition(COLREF,li)
		oCellDebit = oSheet.getCellByPosition(COLDEBIT,li)
		oCellCredit = oSheet.getCellByPosition(COLCRED,li)
		
		'// if Ref non-blank and credit field non-empty, set in previous row;
		'//  else if Ref non-blank and credit field non-empty set in next row.
		if oCellRef.String <> "" then	
			sRef = oCellRef.String

			if oCellCredit.String <> "" then		'// set in previous row
				oTargCell = oSheet.getCellByPosition(COLREF, li-1)
			else									'// set in next row
				oTargCell = oSheet.getCellByPosition(COLREF, li+1)
			endif		
			oTargCell.String = sRef
			
		endif	'// have non-empty reference
		
	next li
	
	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
		oCellAcct = oSheet.getCellByPosition(COLACCT, li)
		oCellRef = oSheet.getCellByPosition(COLREF, li)

		'// check for empty account and try to set it.
		if len(oCellAcct.String) = 0 then
		  sRef = oCellRef.String
		  oCellDesc = oSheet.getCellByPosition(COLDESC, li)
		  sDesc = oCellDesc.String
		  nMatch = -1

dim bHaveMatch	As Boolean
		  bHaveMatch = true
		  
		  '// attempt match on ref field.
		  select case sRef
		   case "Food & Drink"			'// 4012 
		     oCellAcct.SetValue(4012)
		     
		   case "Travel"				'// 4600
		     oCellAcct.SetValue(4600)
		   
		   case "Groceries"				'// 4000
		     oCellAcct.SetValue(4000)
		     
		   case else
		     bHaveMatch = false
		     
		  end select

		 if not bHaveMatch then
		  '// attempt match on description field.          
          for ix = 0 to nMatchCnt
           if instr(sDesc,sMatchStr(ix)) > 0 then
             nMatch = ix
             exit for
           endif
          next ix

		  if nMatch >= 0 then
		  	oCellAcct.SetValue(nAcctVal(nMatch))
		  endif
		 endif		'// not bHaveMatch
		           
		endif	'// empty account string
	
	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetSWAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetSWAccounts	7/29/25.
'/**/
'// SetWFAccounts.bas
'//---------------------------------------------------------------
'// SetWFAccounts - Set missing COAs in FB transactions.
'//		3/8/26.	wmk.
'//---------------------------------------------------------------

public sub SetWFAccounts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetWFAccounts(oTransRange)
'//
'// Entry.	User in FB transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 12/30/25.	wmk.	add "Bank of america" (2047) to lists.
'// 12/13/25.	wmk.	add "Amex epayment (1020) to lists.
'// 7/29/25.	wmk.	add "Sarasota bridge (3040), "American express" (2045),
'// 7/29/25.	 "Citizens" (4090), "Chase credit crd auto" (2043) to lists.
'// 5/10/25.	wmk.	"NIC DOS DIVISION" (SCES) added to matches.
'// 4/21/25.	wmk.	"Interest" added to matches.
'// 4/20/25.	wmk.	"Sarasota bridge ach" added to matches.
'// 11/13/22.	wmk.	*flblue corrected.
'//	11/6/22.	wmk.	original code; adapted from SetFBAccounts.
'//
'//	Notes. The "description" field for each transaction has a
'// text description from the download. Known descriptions are:
'//		edeposit, Fpl, 1st bankcard,co util, amazon, ballards,
'//		prime video, Ssa, mortgage, gulfmed, fblue, cash deposit,
'//		greensky, credit crd epay
'//

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F

'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text

'//	code.
	ON ERROR GOTO ErrorHandler

	'// initialize matching arrays.
	dim nMatchCnt 	As Integer
	nMatchCnt = 24
	dim sMatchStr(nMatchCnt)	As String	'// array of matching strings
	dim nAcctVal(nMatchCnt)		As Integer	'// array of account values
	sMatchStr(0) = "edeposit"				'// 1010
	nAcctVal(0) = 1010
	sMatchStr(1) =  "Fpl"					'// 4040
	nAcctVal(1) = 4040
	sMatchStr(2) =  "1st bankcard"			'// 2041
	nAcctVal(2) = 2041
	sMatchStr(3) =  "co util"				'// 4050
	nAcctVal(3) = 4050
	sMatchStr(4) =  "amazon"				'// 4070
	nAcctVal(4) = 4070
	sMatchStr(5) =  "ballards"				'// 4055
	nAcctVal(5) = 4055
	sMatchStr(6) = "prime video"			'// 4070
	nAcctVal(6) = 4070
	sMatchStr(7) =  "Ssa"					'// 3010
	nAcctVal(7) =  3010
	sMatchStr(8) =  "mortgage"				'// 2100
	nAcctVal(8) =  2100
	sMatchStr(9) =  "gulfmed"				'// 4056
	nAcctVal(9) =  4056
	sMatchStr(10) =  "flblue"				'// 4090
	nAcctVal(10) =  4090
	sMatchStr(11) =  "cash deposit"			'// 1010
	nAcctVal(11) =  1010
	sMatchStr(12) =  "greensky"				'// 2010
	nAcctVal(12) =  2010
	sMatchStr(13) =  "credit crd epay"		'// 2043
	nAcctVal(13) =  2043
	sMatchStr(14) = "Paypal"				'// 1040
	nAcctVal(14) =  1040
	sMatchStr(15) = "Interest payment"		'// 3300
	nAcctVal(15) =  3300
	sMatchStr(16) = "Sarasot bridge ach"	'// 3040
	nAcctVal(16) =  3040
	sMatchStr(17) = "Interest"				'// 3080
	nAcctVal(17) =  3080
	sMatchStr(17) = "NIC DOS DIVISION"		'// 4050 (SCES)
	nAcctVal(17) =  4050
	sMatchStr(18) = "Sarasota bridge"		'// 3040
	nAcctVal(18) =  3040
	sMatchStr(19) = "American express"		'// 2045
	nAcctVal(19) =  2045
	sMatchStr(20) = "Citizens"				'// 4090
	nAcctVal(20) =  4090
	sMatchStr(21) = "Chase credit crd auto"	'// 2043
	nAcctVal(21) =  2043
	sMatchStr(22) = "Amex epayment"			'// 1020
	nAcctVal(22) =  1020
	sMatchStr(23) = "Bank of america"		'// 2047
	nAcctVal(23) =  1020
	sMatchStr(24) = "service fee"			'// 4300
	nAcctVal(24) =	4300

	
	dim nMatch		As Integer
	dim	ix			As Integer
	'// set up sheet object.
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)
	
	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
		oCellAcct = oSheet.getCellByPosition(COLACCT, li)
		oCellRef = oSheet.getCellByPosition(COLREF, li)

		'// check for empty account and try to set it.
		if len(oCellAcct.String) = 0 then
		  sRef = oCellRef.String
		  oCellDesc = oSheet.getCellByPosition(COLDESC, li)
		  sDesc = oCellDesc.String
		  nMatch = -1
          
          for ix = 0 to nMatchCnt
           if instr(sDesc,sMatchStr(ix)) > 0 then
             nMatch = ix
             exit for
           endif
          next ix

		  if nMatch >= 0 then
		  	oCellAcct.SetValue(nAcctVal(nMatch))
		  endif          
		endif
	
	next li

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetWFAccounts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetWFAccounts	3/8/26.
'/**/
'// SetWFAcctWidth.bas
'//---------------------------------------------------------------
'// SetWFAcctWidth - Set column width on WF account columns.
'//		8/31/20.	wmk.	21:00
'//---------------------------------------------------------------

public sub SetWFAcctWidth()

'//	Usage.	macro call or
'//			call SetAcctWidth()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column E width set to 0.67" (1702)
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
dim oDocument   as object
dim oDispatcher as object

	'// code.
	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

	'// set column width for E to 0.67" (1702)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$E$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "ColumnWidth"
	args2(0).Value = 1702
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

end sub		'// end SetWFAcctWidth	8/31/20
'/**/
'// SetWFColHeadings.bas
'//---------------------------------------------------------------
'// SetWFColHeadings - Set WF column headings.
'//		8/31/20.	wmk.	21:30
'//---------------------------------------------------------------

public sub SetWFColHeadings()

'//	Usage.	macro call or
'//			call SetWFColHeadings()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column headings set
'//			Date Description Debit Credit Account Ref
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes.

'// constants.
'// column index values and formatting.
const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy						'// mod051520
const LJUST=1		'// left-justify HoriJustify						'// mod051520
const CJUST=2		'// center HoriJustify								'// mod051520
const RJUST=0		'// right-justify HoriJustify						'// mod051520
const ROW_HEADER=4	'// headings row index

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim oCell	As Object		'// cell working on

	'// code.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = ODoc.Sheets(iSheetIx)

	'// set column headings.
	oCell = oSheet.getCellByPosition(COLDATE, ROW_HEADER)
	oCell.String = "Date"
	oCell.HoriJustify = CJUST
	oCell = oSheet.getCellByPosition(COLTRANS, ROW_HEADER)
	oCell.String = "Description"
	oCell.HoriJustify = LJUST
	oCell = oSheet.getCellByPosition(COLDEBIT, ROW_HEADER)
	oCell.String = "Debit"
	oCell.HoriJustify = RJUST
	oCell = oSheet.getCellByPosition(COLCREDIT, ROW_HEADER)
	oCell.String = "Credit"
	oCell.HoriJustify = RJUST
	oCell = oSheet.getCellByPosition(COLACCT, ROW_HEADER)
	oCell.String = "Account"
	oCell.HoriJustify = CJUST
	oCell = oSheet.getCellByPosition(COLREF, ROW_HEADER)
	oCell.String = "Ref"
	oCell.HoriJustify = CJUST

end sub		'// end SetWFColHeadings	8/31/20
'/**/
'// SetWFDescWidth.bas
'//---------------------------------------------------------------
'// SetWFDescWidth - Set column width on WF description column.
'//		8/31/20.	wmk.	12:30
'//---------------------------------------------------------------

public sub SetWFDescWidth()

'//	Usage.	macro call or
'//			call SetPhoneWidths()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column B width set to 4.0" (10160)
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
dim oDocument   as object
dim oDispatcher as object

	'// code.
	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

	'// set column width for B to 4.0" (10160)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$B$6"

	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())


rem ----------------------------------------------------------------------
'dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ColumnWidth"
	args1(0).Value = 10160

	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args1())

end sub		'// end SetWFDescWidth	8/31/20
'/**/
'// SetWFRefWidth.bas
'//---------------------------------------------------------------
'// SetWFRefWidth - Set column width on WF reference column.
'//		8/31/20.	wmk.	21:00
'//---------------------------------------------------------------

public sub SetWFRefWidth()

'//	Usage.	macro call or
'//			call SetRefWidth()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column F width set to 0.8" (1702)
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
dim oDocument   as object
dim oDispatcher as object

	'// code.
	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

	'// set column width for E to 0.67" (1702)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$F$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "ColumnWidth"
	args2(0).Value = 2032
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

end sub		'// end SetWFRefWidth	8/31/20
'/**/
'// SetWFValsWidth.bas
'//---------------------------------------------------------------
'// SetWFValsWidth - Set column width on WF debit/credit columns.
'//		8/31/20.	wmk.	20:30
'//---------------------------------------------------------------

public sub SetWFValsWidth()

'//	Usage.	macro call or
'//			call SetValsWidths()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column C, D width set to 0.67" (1702)
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
dim oDocument   as object
dim oDispatcher as object

	'// code.
	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

	'// set column width for C to 0.67" (1702)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$C$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "ColumnWidth"
	args2(0).Value = 1702
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

	'// set column width for D to 0.67" (1702)

	'// set up arguments for uno:GoToCell interface
'	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$D$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

end sub		'// end SetWFValsWidth	8/31/20
'/**/
'// SheetExists.bas
'//----------------------------------------------------
'// SheetExists - Determine if sheet exists (no params)
'//		wmk. 5/11/20.
'//----------------------------------------------------
public function SheetExists() as boolean

'//	Usage.	bVar = SheetExists()
'//
'// Entry.	sheet named "Sheet 1" should exist for true
'//
'//	Exit.	bVar = true if "Sheet 1" exists
'//				   false otherwise
'//
'//	Modification history.
'//	---------------------
'//	5/10/20		wmk.	original code
'//	5/15/20.	wmk.	documentation
'//
'//	Notes. Can be modified to accept string parameter and determine
'//	if sheet exists.

'//	local variables.

dim Doc as Object

	'// code.

	Doc = ThisComponent
	SheetExists = Doc.Sheets.hasByName("Sheet1")

end function '// SheetExists
'/**/
'// SheetName.bas
'//--------------------------------------------
'// SheetName - Return sheet name.
'//--------------------------------------------
public function SheetName() as String

dim Doc as Object	'// super class Object
dim Sheet as Object	'// Doc and Sheet as objects

Doc = ThisComponent		'// ThisComponent is the spreadsheet file
'// Sheet = Doc.Sheets.getByName("Sheet 1") '// throws error - 'Sheet 1' not a valid name
'// Sheet = Doc.Sheets(0)		'// access sheet by 0-based index

'//Sheet = Doc.Sheets.This	'// doesnt work...
Sheet = Doc.Sheets.getByName("Sheet1")	'// access sheet by name
'// return Sheet.getName()
'//SheetName = Sheet.getName()
SheetName = Sheet.Name
end function	'// end SheetName function
'/**/
'// SheetPos.bas
'//---------------------------------------------
'// SheetPos - return sheet position 0-based
'//		5/15/20.	wmk.
'//---------------------------------------------
public function SheetPos() as integer

'//	Usage.	iVar = SheetPos()
'//
'// Entry.	user has selected a sheet
'//
'//	Exit.	iVar = sheet index (0-based)
'//
'//	Modification history.
'//	---------------------
'//	5/10/20.	wmk.	original code
'//	5/15/20		wmk.	bug fixes and documentation
'//

'//	local variables.

dim Doc as Object
'dim Sheet as Object
dim oSel as Object
dim oRange as Object
dim iSheetIx as integer

	'// code.

	Doc = ThisComponent
	oSel = Doc.getCurrentSelection()								'// mod051520
	oRange = oSel.RangeAddress										'// mod051520
	iSheetIx = oRange.Sheet											'// mod051520
'Sheet = Doc.Sheets(0)
'// Sheet.Index and Sheet.Pos and Sheet.Number don't work...

SheetPos = iSheetIx													'// mod051520

end function	'// end SheetPos function
'/**/
'// TestCellPassing.bas
function TestCellPassing(pParam As Any) As Integer
msgBox("Passed param is " + pParam)
TestCellPassing = 0
end function 'TestCellPassing
'/**/
'// TransposeFB.bas
'//---------------------------------------------------------------
'// TransposeFB - Transpose FB column data into rows.
'//		7/3/22.	wmk.	22:30
'//---------------------------------------------------------------

sub TransposeFB (psSrcSheet AS String, psSrcCell AS String,_
                    psTargSheet AS String, psTargCell As String)

'// Usage.	TransposeFB( sSrcSheet, sSrcCell, sTargSheet, sTargCell)
'//
'//		sSrcSheet = source sheet name (e.g. 'FB December_2')
'//		sSrcCell = start cell in source sheet (e.g. '$A$1')
'//		sTargSheet = target sheet name (e.g. 'FB December_3')
'//		sTargCell = start cell in target sheet (e.g. '$A$1')
'//
'// use this to transpose a source cell block to a target cellblock
'// e.g. FB transacions are all in column A, imported from
'// FB-Download-mmdd.csv.
'// 	Date			mm/dd/yyyy
'//		empty line
'//		Description		transaction description
'//		Type			[Restaurants.. etc.]
'//		Amount			$x,xxx.yy

'// local variables.
dim sSrcSheet	As String
dim sSrcCell	As String
dim sTargSheet	As String
dim sTargCell	As String
dim iStartRow	As Integer
dim iRowInc		As Integer
dim iTargRow	As Integer

'// code.
	ON ERROR GOTO ErrorHandler
'sSrcCell = "$A$6"		'// psSrcCell
'sTargCell = "$'Sheet2'.$A$3"		'// psTargCell
sSrcSheet = psSrcSheet		'// psSrcSheet
sSrcCell = psSrcCell		'// psSrcCell
sTargSheet = psTargSheet	'// psTargSheet
sTargCell = psTargCell		'// psTargCell

rem ----------------------------------------------------------------------
rem define variables
dim document   as object
dim dispatcher as object
rem ----------------------------------------------------------------------
rem get access to the document
document   = ThisComponent.CurrentController.Frame
dispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

rem ----------------------------------------------------------------------
dim args1(0) as new com.sun.star.beans.PropertyValue
args1(0).Name = "ToPoint"
'args1(0).Value = "$A$6"
args1(0).Value = "$'" & sSrcSheet & "'." & sSrcCell

dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args1())

rem ----------------------------------------------------------------------
dim args2(0) as new com.sun.star.beans.PropertyValue
args2(0).Name = "By"
args2(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args2())

rem ----------------------------------------------------------------------
dim args3(0) as new com.sun.star.beans.PropertyValue
args3(0).Name = "By"
args3(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args3())

rem ----------------------------------------------------------------------
dim args4(0) as new com.sun.star.beans.PropertyValue
args4(0).Name = "By"
args4(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args4())

rem ----------------------------------------------------------------------
dim args5(0) as new com.sun.star.beans.PropertyValue
args5(0).Name = "By"
args5(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args5())

rem ----------------------------------------------------------------------
dispatcher.executeDispatch(document, ".uno:Copy", "", 0, Array())

rem ----------------------------------------------------------------------
dim args7(0) as new com.sun.star.beans.PropertyValue
args7(0).Name = "ToPoint"
'//args7(0).Value = "$A$26"
args7(0).Value = "$'" & sTargSheet & "'." & sTargCell

dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args7())

rem ----------------------------------------------------------------------
dim args8(5) as new com.sun.star.beans.PropertyValue
args8(0).Name = "Flags"
args8(0).Value = "SVD"
args8(1).Name = "FormulaCommand"
args8(1).Value = 0
args8(2).Name = "SkipEmptyCells"
args8(2).Value = false
args8(3).Name = "Transpose"
args8(3).Value = true
args8(4).Name = "AsLink"
args8(4).Value = false
args8(5).Name = "MoveMode"
args8(5).Value = 4

dispatcher.executeDispatch(document, ".uno:InsertContents", "", 0, args8())


rem ----------------------------------------------------------------------
rem define variables

rem ----------------------------------------------------------------------
dim args9(0) as new com.sun.star.beans.PropertyValue
args9(0).Name = "ToPoint"
'args1(0).Value = "$A$6"
args9(0).Value = "$'" & sSrcSheet &  "'." & sSrcCell

dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args9())

NormalExit:
	exit sub

ErrorHandler:
	msgbox("TransposeFB - unprocessed error.")
	GOTO NormalExit

end sub		'// end TransposeFB
'/**/
'// WFPrepImport.bas
'//---------------------------------------------------------------
'// WFPrepImport - Prep Wells Fargo raw download for import.
'//		8/31/20.	wmk.	21:15
'//---------------------------------------------------------------

public sub WFPrepImport()

'//	Usage.	macro call or
'//			call WFPrepImport()
'//
'// Entry.	user in sheet with Wells Fargo raw download data
'//			(see Notes)
'//
'//	Exit.	sheet contents reformatted for import into Personal Accounting
'//
'// Calls.	SetActiveRows, FixDateM, FixTextM, RectValsM, InsRowM,
'//			SetWFDescWidth, SetWFValsWidth, SetWFAcctWidth
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. WF raw data has following fields
'//	date	transaction	amount	*	ref #
'//	'date	uppercase text		'*'	"check #, etc"
'//
'//	Method.
'// WF – insert 5 rows before first row, placing active data at A6
'// insert 2 columns before B to allow for description and debit
'// SetActiveRows
'// Move all descriptions from column F to column B; delete column F
'// run FixDateM to fix dates
'// run FixTextM to fix descriptions uppercase to lowercase
'// run RectValsM to fix amounts to all positive in proper columns;
'// run InsRowM to make double-entries
'// set column widths last to not lose selection while fixing data

'//	constants.
const	COL_DESC=1		'// description column index
const	COL_WFDESC=6	'// column G after new columns inserted

'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim oCell		As Object		'// current scan cell
dim oActSel		As Object	'// active rows selection
dim oNewRange	As Object	'// active rows RangeAddress
'dim oMoveRange	As Object	'// move range spec for F to B

	'// code.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// insert 5 rows allowing headings space
	oSheet.Rows.insertByIndex(0, 5)
	
	'// insert column for debit
	oSheet.Columns.insertByIndex(COL_DESC, 2)
	
	'// use UNO to select rows to process by finding first blank row
	SelectActiveRows()
	oActSel = oDoc.GetCurrentSelection()

	'// set move range using currently selected rows
	'// move descriptions over to column B
	oNewRange = oActSel.RangeAddress
Dim oMoveRange As New com.sun.star.table.CellRangeAddress
	oMoveRange.Sheet = oNewRange.Sheet
	oMoveRange.StartColumn = COL_WFDESC
	oMoveRange.EndColumn = COL_WFDESC
	oMoveRange.StartRow = oNewRange.StartRow	'// start at index 5
	oMoveRange.EndRow = oNewRange.EndRow
Dim oCellAddress As New com.sun.star.table.CellAddress
	oCellAddress.Sheet = oMoveRange.Sheet
	oCellAddress.Column = COL_DESC				'// set target cell
	oCellAddress.Row = oMoveRange.StartRow
	oSheet.moveRange(oCellAddress, oMoveRange)
	
	'// fix date fields
	FixDateM()
	
	'// fix text fields
	RectTextM()
	
	'// rectify values into debit/credit
	RectValsM()
	
	'// insert rows for double-entries
	InsRowM()
	
	'// insert row 0 column headings
	'InsWFColHeadings()

	'// set description column width to 4.0"
	SetWFDescWidth()

	'// set values column widths to 0.67"
	SetWFValsWidth()
	
	'// set account column width to 0.67"
	SetWFAcctWidth()
	
	'// set ref column width to 0.8"
	SetWFRefWidth()
	
NormalExit:
	exit sub
	
end sub		'// end WFPrepImport	8/31/20
'/**/
'// fCheckCOAVersion.bas
'// fCheckCOAVersion.bas
'//--------------------------------------------------------------------
'// fCheckCOAVersion - Check COA version for current build.
'//		4/7/26.	wmk.
'//--------------------------------------------------------------------

public function fCheckCOAVersion() As Boolean

'// Usage.	bvar = fCheckCOAVersion()
'//
'// Entry.	csCOAVersion = version string to match (e.g. BUILD_2026.2.0.4)
'//
'// Exit. bvar = true if version ok; false if not matched.
'//
'// Modification History.
'// ---------------------
'// 4/7/26.		wmk.	build.2026.2.0.10.
'// 3/17/26.	wmk.	build.2026_2.0.9.
'// 3/16/26.	wmk.	build.2026_2.0.8.
'// 3/10/26.	wmk.	build.2026_2.0.7.
'// 2/18/26.	wmk.	build.2026_2.0.6.
'// 1/12/26.	wmk.	BUILD_2026.2.0.5.
'// 1/4/26.		wmk.	original.
'//
'// get BUILD version from sheet "Chart Of Accounts" D6 cell
'//

'// constants.
const csCOAsheet = "Chart of Accounts"
const COL_D = 3
const ROW_VER = 5
const csCOAversion = "BUILD_2026.2.0.10"

'// local variables.
dim bVar 		as Boolean		'// returned value
dim lCol		As Long
dim lRow		As Long
dim oDoc 		as Object
dim oRange 		as Object
dim oSheets 	as Object
dim oSel 		as Object
dim oVerCell 	as Object
dim oSheet 		as Object
dim sVersion	As String		'// extracted version

	'// code.
	ON ERROR GOTO ErrorHandler

	bvar = false
	oRange = new com.sun.star.table.CellRangeAddress
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()			'// get sheet collection
	'oSel = oDoc.getCurrentSelection()	'// get current cell selection(s) info
	'oRange = oSel.RangeAddress			'// extract range information
	oSheet = oSheets.getByName(csCOAsheet)
	oVerCell = oSheet.getCellByPosition(COL_D,ROW_VER)
	sVersion = oVerCell.String
	bvar = (strcomp(sVersion, csCOAVersion)=0)
	
	if NOT bvar then
	 msgbox("** WARNING - Chart of Accounts is " + sVersion + ".." + CHR(13)+CHR(10)_
	  + " expected " & csCOAVersion)
	endif
	
NormalExit:
	fCheckCOAVersion = bvar
	exit function
	
ErrorHandler:
	msgbox(" fCheckCOAVersion - unprocessed error")
	GoTo NormalExit

end function		'// end fCheckCOAVersion	4/7/26.
'/**/
'// fCheckCOAVersion.bas
'// fCheckCOAVersion.bas
'//--------------------------------------------------------------------
'// fCheckCOAVersion - Check COA version for current build.
'//		4/7/26.	wmk.
'//--------------------------------------------------------------------

public function fCheckCOAVersion() As Boolean

'// Usage.	bvar = fCheckCOAVersion()
'//
'// Entry.	csCOAVersion = version string to match (e.g. BUILD_2026.2.0.4)
'//
'// Exit. bvar = true if version ok; false if not matched.
'//
'// Modification History.
'// ---------------------
'// 4/7/26.		wmk.	build.2026.2.0.10.
'// 3/17/26.	wmk.	build.2026_2.0.9.
'// 3/16/26.	wmk.	build.2026_2.0.8.
'// 3/10/26.	wmk.	build.2026_2.0.7.
'// 2/18/26.	wmk.	build.2026_2.0.6.
'// 1/12/26.	wmk.	BUILD_2026.2.0.5.
'// 1/4/26.		wmk.	original.
'//
'// get BUILD version from sheet "Chart Of Accounts" D6 cell
'//

'// constants.
const csCOAsheet = "Chart of Accounts"
const COL_D = 3
const ROW_VER = 5
const csCOAversion = "BUILD_2026.2.0.10"

'// local variables.
dim bVar 		as Boolean		'// returned value
dim lCol		As Long
dim lRow		As Long
dim oDoc 		as Object
dim oRange 		as Object
dim oSheets 	as Object
dim oSel 		as Object
dim oVerCell 	as Object
dim oSheet 		as Object
dim sVersion	As String		'// extracted version

	'// code.
	ON ERROR GOTO ErrorHandler

	bvar = false
	oRange = new com.sun.star.table.CellRangeAddress
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()			'// get sheet collection
	'oSel = oDoc.getCurrentSelection()	'// get current cell selection(s) info
	'oRange = oSel.RangeAddress			'// extract range information
	oSheet = oSheets.getByName(csCOAsheet)
	oVerCell = oSheet.getCellByPosition(COL_D,ROW_VER)
	sVersion = oVerCell.String
	bvar = (strcomp(sVersion, csCOAVersion)=0)
	
	if NOT bvar then
	 msgbox("** WARNING - Chart of Accounts is " + sVersion + ".." + CHR(13)+CHR(10)_
	  + " expected " & csCOAVersion)
	endif
	
NormalExit:
	fCheckCOAVersion = bvar
	exit function
	
ErrorHandler:
	msgbox(" fCheckCOAVersion - unprocessed error")
	GoTo NormalExit

end function		'// end fCheckCOAVersion	4/7/26.
'/**/
'// fCheckOutOfDate.bas
function fCheckOutOfDate() As Boolean
	fCheckOutOfDate = true
'//	local variables.
dim oDoc			As Object	'// generic document object
dim sBaseName		As string	'// target base filename
dim sBasePath		As String	'// target base folder
dim sTargPath		As String	'// target access path
dim sTargFile		As string	'// target filename to open
dim sTerrID			As String	'// local territory ID
dim sFullTargPath	As String	'// full target path
dim sTargetURL		As String	'// target URL
dim oTestDoc		As Object	'// document object

	'// code.
	ON ERROR GOTO ErrorHandler
	oTestDoc = ThisComponent

'// open OUTOFDATE (csv)
    sFullTargPath = "/home/vncwmk3/Accounting/2024/Personal/OUTOFDATE"
		
	sTargetURL = convertToURL(sFullTargPath)
'    Empty() = Array()
dim Args(1)	As new com.sun.star.beans.PropertyValue 
   Args(1).name = "FilterName"
   Args(1).Value = "Text - txt - csv"
   Args(0).name = "Hidden"
   Args(0).value = true
    oTestDoc = StarDesktop.loadComponentFromURL(sTargetURL, "_blank", 0, Args())
    fCheckOutOfDate = true
	oTestDoc.Close(1)
    GOTO ShowOutOfDate

NormalExit:
	exit function
	
ShowOutOfDate:
	msgbox("** WARNING: folder 2024/Personal is OUTOFDATE")
	GoTo NormalExit

	
ErrorHandler:
	fCheckOutOfDate = false
'//	msgbox(" - unprocessed error")
	GoTo NormalExit
	
end function	'// end fCheckOutOfDate	1/5/24.
'/**/
'// fCredValsM.bas
'//--------------------------------------------------------
'// fCredValsM - Credit values from chargecard download.
'//		2/11/22.	wmk.	00:53
'//--------------------------------------------------------

public function fCredValsM(poRange As Object) As Integer
'//	Usage.	iVar = fRectValsM( oRange )macro RectValsM call or
'//
'//			oRange = range of bank transaction download cells
'//
'// Entry.	user has selected a cell/cells within a row or rows
'//			each row contains raw bank download data (see below)
'//			that has been processed to have fields in the following
'//			order:
'//			Date  Description  Debit  Credit  Account  Reference
'//			This function takes the values from the Credit column
'//			and processes them as follows:
'//			if the value is +, it is moved to the Debit column
'//			if the value is -, it is inverted and stays in Credit col
'//
'//	Exit.	row amount fields updated in to match General Ledger row
'//			in accounting spreadsheet (see below)
'//
'// Modification History.
'//	---------------------
'//	7/2/20.		wmk.	original code; adapted from RectValsM
'// 2/11/22.	wmk.	mod to get number format from format of cell ToDo.E4.
'//
'// Notes. This is the third pass through the date. Prior to this,
'// the WFImport or ChaseImport macro will have run fFixDateM and
'//	fRectTextM to correct the date fields from strings, and convert
'// the transaction descriptions to lower case with max length 50 chars.
'// The Chase bank raw data has data in the following columns:
'//	Details Date Description   Amount  Type  Balance  Reference
'//
'// The Wells Fargo bank raw data has the following columns:
'//	Date	Amount	*	Reference	Description
'//
'//	The bank data needs to be extracted to a separate sheet with the
'//	following columns
'//
'//	Date Description Debit Credit Account Ref
'//
'//	This version loops through all selected rows, rectifying values
'//
'// if Credit column is negative, switch sign and leave in place
'//   else	switch sign and move to debit column
'//	set Debit and Credit number formats to x,xxx.00;(x,xxx.00)
'//	  which is number 118 in this sheet
'// the Ref column is centered
'// the Date column is changed from pure text "mm/dd/yyyy" to an
'//	  actual date value and right-justified

'// constants.

'// column index values and formatting.
'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy							'// mod051520
'const LJUST=1		'// left-justify HoriJustify						'// mod051520
const CJUST=2		'// center HoriJustify								'// mod051520
const RJUST=0		'// right-justify HoriJustify						'// mod051520
const DEC2=118		'// decimal with 2 places to right

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
dim iSheetIx as integer
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount

'// field data extraction objects (.Text or .Value) and strings
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim sDebit as string
dim sCredit as string
dim dCredit as double

dim oCellDate	As Object	'// date cell
dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

dim oCellRef	As Object	'// reference cell
dim oRef as object			'// .Text field

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long
dim lRowCount As Long												'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	'// Check that data has been moved by looking at column 0.					'// mod051520
	'// look for "" "DEBIT" "CHECK" "DSLIP" OR "CREDIT" and bail out			'// mod051520
																				'// mod051520
	oCellDate = oSheet.getCellByPosition( COLDATE, lStartRow)				'// mod051520
	sDate = oCellDate.String											'// mod052020

		'// following code only needed for Chase download data.
		if sDate = "DEBIT"  OR sDate = "DSLIP" OR sDate = "CHECK" OR _		
		 sDate = "CREDIT" then													'// mod051520
			msgbox("Sheet still in Chase Bank download column order!"+CHR(13)+CHR(10)_
				+ "Move data to new sheet, eliminating 'Details' column.")		'// mod051520
			exit function															'// mod051520
		endif	'// end not re-ordered error check								'// mod051520
		
	'// get NumberFormat from "ToDo" cell E4
dim oToDoSheet	AS Object
dim oSheetCell	AS Object
dim iNunFormat	AS Integer
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,3)
	iNumFormat = oSheetCell.NumberFormat
		
	for i = 0 to lRowCount
		lThisRow = lStartRow+i		'// set current row

		'// extract credit field properties Text and Value
		oCellCredit = oSheet.getCellByPosition(COLCREDIT, lThisRow)
		oCellDebit = oSheet.getCellByPosition(COLDEBIT, lThisRow)
		oCellRef = oSheet.getCellByPosition(COLREF, lThisRow)
		sCredit = oCellCredit.String

		'// check for nonblank entry; if blank skip
		if sCredit <> "" then

			dCredit = oCellCredit.getValue()

			'// this logic is reverse of bank download, since this
			'// is a credit card account
			if dCredit < 0 then
				oCellDebit.setValue(-dCredit)
				oCellCredit.String = ""
			else
				oCellCredit.setValue(dCredit)	'// move debit to credit column
				oCellDebit.Text.String = ""	'// clear debit column
			endif	'// end dCredit <0

			oCellCredit.NumberFormat = iNumFormat
			oCellDebit.NumberFormat = iNumFormat
		endif	'// end sCredit <> "" conditional

		'// center reference field and format/right-justify date
		oCellRef.HoriJustify = CJUST	'// center reference field

	next i		'// end loop on rows

	'// set Debit column width
	oSheet.Columns(COLDEBIT).Width = 2286	
	iRetValue = 0		'// normal return
	
NormalExit:
	fCredValsM = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fCredValsM - unprocessed error.")
	GoTo NormalExit
	
end function		'// end fCredValsM		2/11/22
'/**/
'// fFixDateM.bas
'//--------------------------------------------------------------
'// fFixDateM - Fix dates in selected range from strings to dates.
'//		7/2/20.	wmk.	20:00
'//--------------------------------------------------------------

public function fFixDateM(poRange As Object) As Integer

'//	Usage.	iVal = fFixDateM( oRange )
'//
'//			oRange = CellRangeAddress in which to fix date fields
'//
'//	Entry.	bank items downloaded from bank web site
'//
'//	Exit.	date fields in selected range are changed from pure
'//			strings "mm/dd/yyy" to date values formatted mm/dd/yy
'//			and right-justified
'//
'// Modification History.
'//	---------------------
'//	7/2/20.		wmk.	original code; adapted from FixDateM
'//
'// Notes. FixDateM is a utility to fix date values that have been
'// imported from bank transaction download. When importing the .csv
'// download file, Calc sets the date as a text string, left-justified.
'// This sub/macro loops through the selected range and converts
'// the "mm/dd/yyy" date strings to date values, and right-justifies
'// them. The code that does this should also be added to RectVals
'// and RectValsM, the first-pass subs/macros for processing
'// imported bank transactions.

'// constants.
const COLDATE=0		'// Date - column A
'const COLTRANS=1		'// Transaction - column B
'const COLDEBIT=2	'// Debit - column C
'const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
'const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
'const LJUST=1		'// left-justify HoriJustify
'const CJUST=2		'// center HoriJustify
const RJUST=3		'// right-justify HoriJustify
'$

'// local variables.
dim iRetValue	As Integer	'// returned value
Dim oDoc As Object
Dim oSheet As Object
dim iSheetIx as integer
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim sDate as String

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long


'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets.getByIndex(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	for i = 0 to lRowCount

		lThisRow = lStartRow+i		'// set current row

'//--------------Debugging-------------------------
'msgbox("Current row: "+(lThisRow+1)
'//--------------end Debugging---------------------

		oCellDate = oSheet.getCellByPosition( COLDATE, lThisRow)
		oDate= oCellDate.Text			'// grab date field so can set number format
'
'		sDate = oDate.String
		sDate = oCellDate.String		'// text date
		oDate.Value = DateValue(sDate)
		oDate.NumberFormat =  MMDDYY	'// mm/dd/yy format
		oCellDate.HoriJustify = RJUST	'// right-justify date
	next i		'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fFixDateM = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fFixDateM - unprocessed error.")
	GoTo NormalExit

end function	'// end fFixDateM
'/**/
'// fIdxToCol.bas
'//---------------------------------------------------------
'// fIdxToCol - convert numerical index to column letter(s).
'//		6/1/25.
'//---------------------------------------------------------
function fIdxToCol( plColIndex ) as string

'//	Usage.	sColumn = fIdxToCol( lColIndex )
'//
'//			lColIndex = 0-based column index (long)
'//
'//	Exit.	sColumn = "A" .. "ZZ"
'//			if lColIndex > 52 "You gotta be kidding")

dim sColumn as string

sColumn = "You gotta be kidding"

if plColIndex <= 25 then
	sColumn = CHR(65+plColIndex)
elseif plColIndex <=52 then
	sColumn = "A" + CHR(65+plColIndex)
endif

fIdxToCol = sColumn
end function	'// end fIdxToCol 6/1/25
'/**/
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
'// fImportWF.bas
'//---------------------------------------------------------------
'// fImportWF - Import WellsFargo banking transactions.
'//		7/5/20.	wmk.	14:30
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
'//	7/5/20.		wmk.	original code; adapted from fImportChase
'//
'//	Notes.
'// Wells Fargo raw download columns
'// Date Amount * Ref Description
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
'// fInsAXCredRowM.bas
'//---------------------------------------------------------------
'// fInsAXCredRowM - Insert credit entry row above all rows selected.
'//		12/31/25.	wmk.	22:16
'//---------------------------------------------------------------

public function fInsAXCredRowM(poRange As Object, pnChargeCOA) As Integer

'//	Usage.	iVar = fInsFBCredRowM(oRange, nChargeCOA))
'//
'//		oRange = CellRangeAddress of imported bank transactions
'//		nChargeCOA = charge account COA (e.g. cnAXChargeCOA)
'//
'// Entry.	user has selected a range of cells in desired row(s) to duplicate
'//			forming double entry transaction compatible with General Ledger
'//			account sheet (see Notes)
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in original E replaced with "1020"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	---------------------
'// 10/22/23.	wmk.	original code; adapted from fInsCredRowM (SW Visa).
'//	Legacy mods.
'//	7/3/20.		wmk.	adapted to function from InsRowM sub
'//	5/14/20		wmk.	adapted from InsRow to handle multiple entries
'//	5/15/20		wmk.	bug fix lInsertRow misspelled in oCellRef getbyindex
'//						add code to shift transaction string to lowercase
'//	5/16/20.	wmk.	bug fixes; if row above has centered fields, newly added
'//						row gets centered fields so force correct alignment
'//						on new line fields; truncate maximum transaction length
'//						by adding new constant and setting length; fix bug
'//						where new account number being set to value 0 if empty
'//	6/8/20.		wmk.	vars added to dims to comply with EXPLICIT.
'// 2/10/22.	wmk.	bug fix where 1020 being stored in wrong entry.
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// Buglist: setting 0 in new account field value; not shifting old
'// transaction ficld to lowercase; for debit entry should insert new
'// line below and increment by 3 next pass
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F

'// cell formating constants.

const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify
const MAXTRANSL=50	'// maximum transaction text length

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string
dim	lNewRow as long
dim lInsertRow as long

'// transaction lowercase conversion vars.							'//	051520
dim nTranslen as integer											'//	051520
dim nRightlen as integer											'//	051520
dim sNewTrans as String												'//	051520
dim sTransLC as String												'//	051520
dim nSaveCnt as integer												'//	051520

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim bInsertBelow as boolean		'// flag for deposit line insertion	'// mod051620
dim lRowCount As Long												'// mod060820
dim sStyle As String												'// mod060820
dim oTransB As Object												'// mod060820
dim oRefB As Object													'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
'	oSel = oDoc.getCurrentSelection()
'	oRange = oSel.RangeAddress
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// set row from selection information and extract date, transaction,
	'// credit amount, and COA account number cells
	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow
	lNewRow = lStartRow - 2			'// kludge new row for loop
	lInsertRow = lStartRow

	for i = 0 to lRowCount
		oCellDate = oSheet.getCellByPosition( COLDATE, lInsertRow)
		oCellTrans = oSheet.getCellByPosition( COLTRANS, lInsertRow)
		oCellDebit = oSheet.getCellByPosition( COLDEBIT, lInsertRow)
		oCellCredit = oSheet.getCellByPosition( COLCREDIT, lInsertRow)
		oCellAcct = oSheet.getCellByPosition( COLACCT, lInsertRow)
		oCellRef = oSheet.getCellByPosition( COLREF, lInsertRow)
		oDate = oCellDate.Text
		sDate = oDate.String
		sStyle = oDate.CellStyle
		lDateFormat = oDate.NumberFormat

	'// extract transaction string and eliminate excessive uppercase
	'// make IRS exception on initial string uppercase					'//	051520
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
	
		nTransLen = Len(sTrans)											'//	051520
																	'//	051520
		if Left(sTrans,3) = "IRS" then									'//	051520
			nSaveCnt = 3												'//	051520
		else															'//	051520
			nSaveCnt = 1												'//	051520
		endif	'// end IRS conditional									'//	051520
																	'//	051520
		sNewTrans = left(sTrans, nSaveCnt )	'// extract initial uppercase	'//	051520
		sTransLC = LCase(Right(sTrans, nTransLen-nSaveCnt))				'//	051520
		sTrans = sNewTrans + sTransLC									'//	051520
		sTrans = Left(sTrans,MAXTRANSL)									'// mod051620
		oTrans.String = sTrans											'// mod051620
		sStyle = oTrans.CellStyle

		'// extract reference string
		oRef = oCellRef.Text
		sRef = oRef.String

		'//	extract debit, credit, and account fields

		oDebit = oCellDebit.Text
		oCredit = oCellCredit.Text
		oAcct = oCellAcct.Text
		sDebit = oDebit.String
		sCredit = oCredit.String
		sAcct = oAcct.String

		'// set bInsertBelow flag if Debit field is non-empty

		bInsertBelow = (sDebit <> "")													'// mod051620

		if bInsertBelow then															'// mod051620
			lInsertRow = lInsertRow+1				'// increment insert row			'// mod051620
		endif																			'// mod051620
	
		oSheet.Rows.insertByIndex(lInsertRow, 1)	'// insert new row					'// mod051620

'// get contents of columns 0, 1, 3 and 4 of current selection row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4


		lNewRow = lInsertRow		'// the newly added row gets the old row number
		
		'// set up new cell objects
		oCellDateB = oSheet.getCellByPosition( COLDATE, lNewRow)
		oCellTransB = oSheet.getCellByPosition( COLTRANS, lNewRow)
		oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lNewRow)
		oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lNewRow)
		oCellAcctB = oSheet.getCellByPosition( COLACCT, lNewRow)
		oCellRefB = oSheet.getCellByPosition( COLREF, lNewRow)

		'// copy date to new row
		oCellDateB.setValue(oCellDate.getValue())
		oCellDateB.NumberFormat = oDate.NumberFormat
		oCellDateB.HoriJustify = RJUST		'// reset alignment since row above might be diff	'// mod051620

		'// duplicate transaction field
		oTransB = oCellTransB.Text
		oTransB.String = sTrans
		oCellTransB.HoriJustify = LJUST		'// left-justify since row above might be diff		'// mod051620

		'// copy old credit field to new debit field
		'// or old debit field to new credit field (insert below)

		if bInsertBelow then													'// mod051620
			oCellCreditB.setValue(oCellDebit.getValue())						'// mod051620
			oCellCreditB.NumberFormat = oDebit.NumberFormat						'// mod051620
			oCellCreditB.HoriJustify = RJUST									'// mod051620
'			oCellDebit.String = ""
		else		'// insert above											'// mod051620
			oCellDebitB.setValue(oCellCredit.getValue())						'// mod051620
			oCellDebitB.NumberFormat = oCredit.NumberFormat						'// mod051620
			oCellDebitB.HoriJustify = RJUST		'// always right justify		'// mod051620
'			oCellCredit.String = ""
		endif	'// end bInsertBelow conditional								'// mod051620

	'// move COA account field to new; set new acct to passed COA
		'oCellAcctB = oCellAcct													'// mod051620
		oCellAcct.HoriJustify = CJUST											'// mod051620
		oCellAcctB.setValue(pnChargeCOA)
'		oCellAcctB.setValue(2043)	'// Southwest Visa liability acct			'// mod102022
		oCellAcct.HoriJustify = CJUST

		oCellRefB.HoriJustify = CJUST
		oRefB = oCellRefB.Text
		oRefB.String = sRef
		oCellRef.HoriJustify = CJUST
	
		if bInsertBelow then													'// mod051620
			lInsertRow = lInsertRow + 1											'// mod051620
		else
			lInsertRow = lInsertRow + 2
		endif	'// end if new inserted below									'// mod051620
	
	next i	'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fInsAXCredRowM = iRetValue
	exit function
	
ErrorHandler:
	msgbox("fInsAXCredRowM - unprocessed error.")
	GoTo NormalExit

end function	'// end fInsAXCredRowM	12/31/25.
'/**/
'// fInsCrRowM.bas
'//---------------------------------------------------------------
'// fInsCrRowM - Insert credit accounting entry row above all rows selected.
'//		10/28/23.	wmk.	16:14
'//---------------------------------------------------------------

public function fInsCrRowM(poRange As Object, pnCOAValue as Integer) As Integer

'//	Usage.	iVar = fInsRowM(oRange, nCOAValue)
'//
'//			oRange = CellRangeAddress of imported credit transactions
'//			nCOAValue = COA account to set in transactions
'//
'// Entry.	user has selected a range of cells in desired row(s) to duplicate
'//			forming double entry transaction compatible with General Ledger
'//			account sheet (see Notes)
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in new E replaced with "2041"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	---------------------
'// 10/27/23.	wmk.	bug fix where + values (payments) are inserting 2 rows
'//				 for a total of 3.
'// Legacy mods.
'// 10/26/22.	wmk.	fix account # and date issues.
'// 11/8/22.	wmk.	add COA value as passed parameter for supporting FirstBankcard
'//				 and Southwest Visa.
'// Legacy mods.
'//	7/3/20.		wmk.	adapted to function from InsRowM sub
'//	5/14/20		wmk.	adapted from InsRow to handle multiple entries
'//	5/15/20		wmk.	bug fix lInsertRow misspelled in oCellRef getbyindex
'//						add code to shift transaction string to lowercase
'//	5/16/20.	wmk.	bug fixes; if row above has centered fields, newly added
'//						row gets centered fields so force correct alignment
'//						on new line fields; truncate maximum transaction length
'//						by adding new constant and setting length; fix bug
'//						where new account number being set to value 0 if empty
'//	6/8/20.		wmk.	vars added to dims to comply with EXPLICIT
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// Buglist: setting 0 in new account field value; not shifting old
'// transaction field to lowercase; for debit entry should insert new
'// line below and increment by 3 next pass
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F

'// cell formating constants.

const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify
const MAXTRANSL=50	'// maximum transaction text length

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string
dim	lNewRow as long
dim lOldRow as long
dim lInsertRow as long

'// transaction lowercase conversion vars.							'//	051520
dim nTranslen as integer											'//	051520
dim nRightlen as integer											'//	051520
dim sNewTrans as String												'//	051520
dim sTransLC as String												'//	051520
dim nSaveCnt as integer												'//	051520

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim bInsertBelow as boolean		'// flag for deposit line insertion	'// mod051620
dim lRowCount As Long												'// mod060820
dim sStyle As String												'// mod060820
dim oTransB As Object												'// mod060820
dim oRefB As Object													'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
'	oSel = oDoc.getCurrentSelection()
'	oRange = oSel.RangeAddress
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// set row from selection information and extract date, transaction,
	'// credit amount, and COA account number cells
	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow
	lNewRow = lStartRow - 2			'// kludge new row for loop
	lInsertRow = lStartRow

	for i = 0 to lRowCount
		oCellDate = oSheet.getCellByPosition( COLDATE, lInsertRow)
		oCellTrans = oSheet.getCellByPosition( COLTRANS, lInsertRow)
		oCellDebit = oSheet.getCellByPosition( COLDEBIT, lInsertRow)
		oCellCredit = oSheet.getCellByPosition( COLCREDIT, lInsertRow)
		oCellAcct = oSheet.getCellByPosition( COLACCT, lInsertRow)
		oCellRef = oSheet.getCellByPosition( COLREF, lInsertRow)
		sDate = oCellDate.String
		sStyle = oCellDate.CellStyle
		lDateFormat = oCellDate.NumberFormat

	'// extract transaction string and eliminate excessive uppercase
	'// make IRS exception on initial string uppercase					'//	051520
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
	
		nTransLen = Len(sTrans)											'//	051520
																	'//	051520
		if Left(sTrans,3) = "IRS" then									'//	051520
			nSaveCnt = 3												'//	051520
		else															'//	051520
			nSaveCnt = 1												'//	051520
		endif	'// end IRS conditional									'//	051520
																	'//	051520
		sNewTrans = left(sTrans, nSaveCnt )	'// extract initial uppercase	'//	051520
		sTransLC = LCase(Right(sTrans, nTransLen-nSaveCnt))				'//	051520
		sTrans = sNewTrans + sTransLC									'//	051520
		sTrans = Left(sTrans,MAXTRANSL)									'// mod051620
		oTrans.String = sTrans											'// mod051620
		sStyle = oTrans.CellStyle

		'// extract reference string
		oRef = oCellRef.Text
		sRef = oRef.String

		'//	extract debit, credit, and account fields

		oDebit = oCellDebit.Text
		oCredit = oCellCredit.Text
		oAcct = oCellAcct.Text
		sDebit = oDebit.String
		sCredit = oCredit.String
		sAcct = oAcct.String

		'// set bInsertBelow flag if Debit field is non-empty

		bInsertBelow = (sDebit <> "")													'// mod051620
		if bInsertBelow then															'// mod051620
			lNewRow = lInsertRow+1				'// increment insert row				'// mod051620
			lOldRow = lInsertRow
		else
			lNewRow = lInsertRow
			lOldRow = lInsertRow+1
		endif																			'// mod051620
	
		oSheet.Rows.insertByIndex(lNewRow, 1)	'// insert new row					'// mod051620

'// get contents of columns 0, 1, 3 and 4 of current selection row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4


'		lNewRow = lInsertRow		'// the newly added row gets the old row number
		
		'// set up new cell objects
		oCellDateB = oSheet.getCellByPosition( COLDATE, lNewRow)
		oCellTransB = oSheet.getCellByPosition( COLTRANS, lNewRow)
		oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lNewRow)
		oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lNewRow)
		oCellAcctB = oSheet.getCellByPosition( COLACCT, lNewRow)
		oCellRefB = oSheet.getCellByPosition( COLREF, lNewRow)

if 1=0 then
		'// copy date to new row
		if bInsertBelow then
		 oCellDate = oSheet.getCellByPosition(COLDATE, lInsertRow)
		else
		 oCellDate = oSheet.getCellByPosition(COLDATE, lInsertRow+1)
		endif
endif		
		oCellDate = oSheet.getCellByPosition(COLDATE, lOldRow)
		oCellDateB.setValue(oCellDate.getValue())
		oCellDateB.String = sDate

		'// calculate Date(year,month,day)
		oCellDateB.setValue(DateValue(sDate,"mm/dd/yyyy"))
'		oCellDateB.NumberFormat = oCellDate.NumberFormat
		oCellDateB.NumberFormat = lDateFormat
		oCellDateB.HoriJustify = RJUST		'// reset alignment since row above might be diff	'// mod051620

		'// duplicate transaction field
		oTransB = oCellTransB.Text
		oTransB.String = sTrans
		oCellTransB.HoriJustify = LJUST		'// left-justify since row above might be diff		'// mod051620

		'// copy old credit field to new debit field
		'// or old debit field to new credit field (insert below)

		if bInsertBelow then													'// mod051620
			oCellCreditB.setValue(oCellDebit.getValue())						'// mod051620

'			oCellCreditB.setValue(oCellCredit.getValue())						'// mod120322
'			oCellCredit.setValue(oCellDebit.getValue())
'			oCellDebit.setValue(0.)
			oCellCreditB.NumberFormat = oDebit.NumberFormat						'// mod051620
			oCellCreditB.HoriJustify = RJUST									'// mod051620
'			oCellDebit.String = ""
		else		'// insert above											'// mod051620
			oCellDebitB.setValue(oCellCredit.getValue())						'// mod051620
			oCellDebitB.NumberFormat = oCredit.NumberFormat						'// mod051620
			oCellDebitB.HoriJustify = RJUST		'// always right justify		'// mod051620
'			oCellCredit.String = ""
		endif	'// end bInsertBelow conditional								'// mod051620

	'// move COA account field to new; replace with pnCOAValue
'		oCellAcctB = oCellAcct													'// mod051620
		oCellAcct.HoriJustify = CJUST											'// mod051620

if 1=0 then
		if instr(oCellTrans.String,"payment") > 0 then
			oCellAcctB.setValue(pnCOAValue)
		else
			oCellAcct.setValue(pnCOAValue)
		endif
endif
		'// always set COA value in old row.
		oCellAcct.setValue(pnCOAValue)

		oCellAcct.HoriJustify = CJUST
		oCellAcctB.HoriJustify = CJUST
		oCellRefB.HoriJustify = CJUST
		oRefB = oCellRefB.Text
		oRefB.String = sRef
		oCellRef.HoriJustify = CJUST
	
		if bInsertBelow then													'// mod051620
			lInsertRow = lNewRow + 1											'// mod051620
		else
			lInsertRow = lOldRow + 1
		endif	'// end if new inserted below									'// mod051620
	
	next i	'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fInsCrRowM = iRetValue
	exit function

ErrorHandler:
	msgBox("fInsCRRowM - unprocessed error.")
	GoTo NormalExit

end function '// end fInsCrRowM		10/28/23.
'/**/
'// fInsCrRowM9.bas
'//---------------------------------------------------------------
'// fInsCrRowM - Insert credit accounting entry row above all rows selected.
'//		10/27/23.	wmk.	22:50
'//---------------------------------------------------------------

public function fInsCrRowM9(poRange As Object, pnCOAValue as Integer) As Integer

'//	Usage.	iVar = fInsRowM(oRange, nCOAValue)
'//
'//			oRange = CellRangeAddress of imported credit transactions
'//			nCOAValue = COA account to set in transactions
'//
'// Entry.	user has selected a range of cells in desired row(s) to duplicate
'//			forming double entry transaction compatible with General Ledger
'//			account sheet (see Notes)
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in new E replaced with "2041"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	---------------------
'// 10/26/22.	wmk.	fix account # and date issues.
'// 11/8/22.	wmk.	add COA value as passed parameter for supporting FirstBankcard
'//				 and Southwest Visa.
'// Legacy mods.
'//	7/3/20.		wmk.	adapted to function from InsRowM sub
'//	5/14/20		wmk.	adapted from InsRow to handle multiple entries
'//	5/15/20		wmk.	bug fix lInsertRow misspelled in oCellRef getbyindex
'//						add code to shift transaction string to lowercase
'//	5/16/20.	wmk.	bug fixes; if row above has centered fields, newly added
'//						row gets centered fields so force correct alignment
'//						on new line fields; truncate maximum transaction length
'//						by adding new constant and setting length; fix bug
'//						where new account number being set to value 0 if empty
'//	6/8/20.		wmk.	vars added to dims to comply with EXPLICIT
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// Buglist: setting 0 in new account field value; not shifting old
'// transaction field to lowercase; for debit entry should insert new
'// line below and increment by 3 next pass
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F

'// cell formating constants.

const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify
const MAXTRANSL=50	'// maximum transaction text length

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string
dim	lNewRow as long
dim lOldRow as long
dim lInsertRow as long

'// transaction lowercase conversion vars.							'//	051520
dim nTranslen as integer											'//	051520
dim nRightlen as integer											'//	051520
dim sNewTrans as String												'//	051520
dim sTransLC as String												'//	051520
dim nSaveCnt as integer												'//	051520

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim bInsertBelow as boolean		'// flag for deposit line insertion	'// mod051620
dim lRowCount As Long												'// mod060820
dim sStyle As String												'// mod060820
dim oTransB As Object												'// mod060820
dim oRefB As Object													'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
'	oSel = oDoc.getCurrentSelection()
'	oRange = oSel.RangeAddress
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// set row from selection information and extract date, transaction,
	'// credit amount, and COA account number cells
	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow
	lNewRow = lStartRow - 2			'// kludge new row for loop
	lInsertRow = lStartRow

	for i = 0 to lRowCount
		oCellDate = oSheet.getCellByPosition( COLDATE, lInsertRow)
		oCellTrans = oSheet.getCellByPosition( COLTRANS, lInsertRow)
		oCellDebit = oSheet.getCellByPosition( COLDEBIT, lInsertRow)
		oCellCredit = oSheet.getCellByPosition( COLCREDIT, lInsertRow)
		oCellAcct = oSheet.getCellByPosition( COLACCT, lInsertRow)
		oCellRef = oSheet.getCellByPosition( COLREF, lInsertRow)
		sDate = oCellDate.String
		sStyle = oCellDate.CellStyle
		lDateFormat = oCellDate.NumberFormat

	'// extract transaction string and eliminate excessive uppercase
	'// make IRS exception on initial string uppercase					'//	051520
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
	
		nTransLen = Len(sTrans)											'//	051520
																	'//	051520
		if Left(sTrans,3) = "IRS" then									'//	051520
			nSaveCnt = 3												'//	051520
		else															'//	051520
			nSaveCnt = 1												'//	051520
		endif	'// end IRS conditional									'//	051520
																	'//	051520
		sNewTrans = left(sTrans, nSaveCnt )	'// extract initial uppercase	'//	051520
		sTransLC = LCase(Right(sTrans, nTransLen-nSaveCnt))				'//	051520
		sTrans = sNewTrans + sTransLC									'//	051520
		sTrans = Left(sTrans,MAXTRANSL)									'// mod051620
		oTrans.String = sTrans											'// mod051620
		sStyle = oTrans.CellStyle

		'// extract reference string
		oRef = oCellRef.Text
		sRef = oRef.String

		'//	extract debit, credit, and account fields

		oDebit = oCellDebit.Text
		oCredit = oCellCredit.Text
		oAcct = oCellAcct.Text
		sDebit = oDebit.String
		sCredit = oCredit.String
		sAcct = oAcct.String

		'// set bInsertBelow flag if Debit field is non-empty

		bInsertBelow = (sDebit <> "")													'// mod051620
		if bInsertBelow then															'// mod051620
			lNewRow = lInsertRow+1				'// increment insert row				'// mod051620
			lOldRow = lInsertRow
		else
			lNewRow = lInsertRow
			lOldRow = lInsertRow+1
		endif																			'// mod051620
	
		oSheet.Rows.insertByIndex(lNewRow, 1)	'// insert new row					'// mod051620

'// get contents of columns 0, 1, 3 and 4 of current selection row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4


'		lNewRow = lInsertRow		'// the newly added row gets the old row number
		
		'// set up new cell objects
		oCellDateB = oSheet.getCellByPosition( COLDATE, lNewRow)
		oCellTransB = oSheet.getCellByPosition( COLTRANS, lNewRow)
		oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lNewRow)
		oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lNewRow)
		oCellAcctB = oSheet.getCellByPosition( COLACCT, lNewRow)
		oCellRefB = oSheet.getCellByPosition( COLREF, lNewRow)

if 1=0 then
		'// copy date to new row
		if bInsertBelow then
		 oCellDate = oSheet.getCellByPosition(COLDATE, lInsertRow)
		else
		 oCellDate = oSheet.getCellByPosition(COLDATE, lInsertRow+1)
		endif
		oCellDateB.setValue(oCellDate.getValue())
		oCellDateB.String = sDate
endif		
		'// calculate Date(year,month,day)
		oCellDateB.setValue(DateValue(sDate,"mm/dd/yyyy"))
'		oCellDateB.NumberFormat = oCellDate.NumberFormat
		oCellDateB.NumberFormat = lDateFormat
		oCellDateB.HoriJustify = RJUST		'// reset alignment since row above might be diff	'// mod051620

		'// duplicate transaction field
		oTransB = oCellTransB.Text
		oTransB.String = sTrans
		oCellTransB.HoriJustify = LJUST		'// left-justify since row above might be diff		'// mod051620

		'// copy old credit field to new debit field
		'// or old debit field to new credit field (insert below)

		if bInsertBelow then													'// mod051620
			oCellCreditB.setValue(oCellDebit.getValue())						'// mod051620

'			oCellCreditB.setValue(oCellCredit.getValue())						'// mod120322
'			oCellCredit.setValue(oCellDebit.getValue())
'			oCellDebit.setValue(0.)
			oCellCreditB.NumberFormat = oDebit.NumberFormat						'// mod051620
			oCellCreditB.HoriJustify = RJUST									'// mod051620
			oCellAcctB.SetValue(pnCOAValue)	'// NEW
'			oCellDebit.String = ""
		else		'// insert above											'// mod051620
			oCellDebitB.setValue(oCellCredit.getValue())						'// mod051620
			oCellDebitB.NumberFormat = oCredit.NumberFormat						'// mod051620
			oCellDebitB.HoriJustify = RJUST		'// always right justify		'// mod051620
			OCellAcct.SetValue(pnCOAValue)	'// NEW
'			oCellCredit.String = ""
		endif	'// end bInsertBelow conditional								'// mod051620

	'// move COA account field to new; replace with pnCOAValue
'		oCellAcctB = oCellAcct													'// mod051620
		oCellAcct.HoriJustify = CJUST											'// mod051620
if 1=0 then		'// NEW		
		if instr(oCellTrans.String,"payment") > 0_
		 or instr(oCellTrans.String,"Payment") > 0 then
'			oCellAcctB.setValue(pnCOAValue)
			oCellAcct.setValue(pnCOAValue)
		else
'			oCellAcct.setValue(pnCOAValue)
			oCellAcctB.setValue(pnCOAValue)
		endif
endif	'//NEW

		oCellAcct.HoriJustify = CJUST
		oCellAcctB.HoriJustify = CJUST
		oCellRefB.HoriJustify = CJUST
		oRefB = oCellRefB.Text
		oRefB.String = sRef
		oCellRef.HoriJustify = CJUST
	
		if bInsertBelow then													'// mod051620
			lInsertRow = lNewRow + 1											'// mod051620
		else
			lInsertRow = lOldRow + 1
		endif	'// end if new inserted below									'// mod051620
	
	next i	'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fInsCrRowM = iRetValue
	exit function

ErrorHandler:
	msgBox("fInsCRRowM - unprocessed error.")
	GoTo NormalExit

end function '// end fInsCrRowM		10/27/23.
'/**/
'// fInsCredRowM.bas
'//---------------------------------------------------------------
'// fInsCredRowM - Insert credit entry row above all rows selected.
'//		10/22/23.	wmk.	02:50
'//---------------------------------------------------------------

public function fInsCredRowM(poRange As Object) As Integer

'//	Usage.	iVar = fInsCredRowM(oRange)
'//
'//			oRange = CellRangeAddress of imported bank transactions
'//
'//
'// Entry.	user has selected a range of cells in desired row(s) to duplicate
'//			forming double entry transaction compatible with General Ledger
'//			account sheet (see Notes)
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in original E replaced with "1020"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	---------------------
'// 10/22/23.	wmk.	use cnSWChargeCOA to set COA field.
'//	Legacy mods.
'//	7/3/20.		wmk.	adapted to function from InsRowM sub
'//	5/14/20		wmk.	adapted from InsRow to handle multiple entries
'//	5/15/20		wmk.	bug fix lInsertRow misspelled in oCellRef getbyindex
'//						add code to shift transaction string to lowercase
'//	5/16/20.	wmk.	bug fixes; if row above has centered fields, newly added
'//						row gets centered fields so force correct alignment
'//						on new line fields; truncate maximum transaction length
'//						by adding new constant and setting length; fix bug
'//						where new account number being set to value 0 if empty
'//	6/8/20.		wmk.	vars added to dims to comply with EXPLICIT.
'// 2/10/22.	wmk.	bug fix where 1020 being stored in wrong entry.
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// Buglist: setting 0 in new account field value; not shifting old
'// transaction ficld to lowercase; for debit entry should insert new
'// line below and increment by 3 next pass
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F

'// cell formating constants.

const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify
const MAXTRANSL=50	'// maximum transaction text length

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string
dim	lNewRow as long
dim lInsertRow as long

'// transaction lowercase conversion vars.							'//	051520
dim nTranslen as integer											'//	051520
dim nRightlen as integer											'//	051520
dim sNewTrans as String												'//	051520
dim sTransLC as String												'//	051520
dim nSaveCnt as integer												'//	051520

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim bInsertBelow as boolean		'// flag for deposit line insertion	'// mod051620
dim lRowCount As Long												'// mod060820
dim sStyle As String												'// mod060820
dim oTransB As Object												'// mod060820
dim oRefB As Object													'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
'	oSel = oDoc.getCurrentSelection()
'	oRange = oSel.RangeAddress
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// set row from selection information and extract date, transaction,
	'// credit amount, and COA account number cells
	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow
	lNewRow = lStartRow - 2			'// kludge new row for loop
	lInsertRow = lStartRow

	for i = 0 to lRowCount
		oCellDate = oSheet.getCellByPosition( COLDATE, lInsertRow)
		oCellTrans = oSheet.getCellByPosition( COLTRANS, lInsertRow)
		oCellDebit = oSheet.getCellByPosition( COLDEBIT, lInsertRow)
		oCellCredit = oSheet.getCellByPosition( COLCREDIT, lInsertRow)
		oCellAcct = oSheet.getCellByPosition( COLACCT, lInsertRow)
		oCellRef = oSheet.getCellByPosition( COLREF, lInsertRow)
		oDate = oCellDate.Text
		sDate = oDate.String
		sStyle = oDate.CellStyle
		lDateFormat = oDate.NumberFormat

	'// extract transaction string and eliminate excessive uppercase
	'// make IRS exception on initial string uppercase					'//	051520
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
	
		nTransLen = Len(sTrans)											'//	051520
																	'//	051520
		if Left(sTrans,3) = "IRS" then									'//	051520
			nSaveCnt = 3												'//	051520
		else															'//	051520
			nSaveCnt = 1												'//	051520
		endif	'// end IRS conditional									'//	051520
																	'//	051520
		sNewTrans = left(sTrans, nSaveCnt )	'// extract initial uppercase	'//	051520
		sTransLC = LCase(Right(sTrans, nTransLen-nSaveCnt))				'//	051520
		sTrans = sNewTrans + sTransLC									'//	051520
		sTrans = Left(sTrans,MAXTRANSL)									'// mod051620
		oTrans.String = sTrans											'// mod051620
		sStyle = oTrans.CellStyle

		'// extract reference string
		oRef = oCellRef.Text
		sRef = oRef.String

		'//	extract debit, credit, and account fields

		oDebit = oCellDebit.Text
		oCredit = oCellCredit.Text
		oAcct = oCellAcct.Text
		sDebit = oDebit.String
		sCredit = oCredit.String
		sAcct = oAcct.String

		'// set bInsertBelow flag if Debit field is non-empty

		bInsertBelow = (sDebit <> "")													'// mod051620

		if bInsertBelow then															'// mod051620
			lInsertRow = lInsertRow+1				'// increment insert row			'// mod051620
		endif																			'// mod051620
	
		oSheet.Rows.insertByIndex(lInsertRow, 1)	'// insert new row					'// mod051620

'// get contents of columns 0, 1, 3 and 4 of current selection row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4


		lNewRow = lInsertRow		'// the newly added row gets the old row number
		
		'// set up new cell objects
		oCellDateB = oSheet.getCellByPosition( COLDATE, lNewRow)
		oCellTransB = oSheet.getCellByPosition( COLTRANS, lNewRow)
		oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lNewRow)
		oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lNewRow)
		oCellAcctB = oSheet.getCellByPosition( COLACCT, lNewRow)
		oCellRefB = oSheet.getCellByPosition( COLREF, lNewRow)

		'// copy date to new row
		oCellDateB.setValue(oCellDate.getValue())
		oCellDateB.NumberFormat = oDate.NumberFormat
		oCellDateB.HoriJustify = RJUST		'// reset alignment since row above might be diff	'// mod051620

		'// duplicate transaction field
		oTransB = oCellTransB.Text
		oTransB.String = sTrans
		oCellTransB.HoriJustify = LJUST		'// left-justify since row above might be diff		'// mod051620

		'// copy old credit field to new debit field
		'// or old debit field to new credit field (insert below)

		if bInsertBelow then													'// mod051620
			oCellCreditB.setValue(oCellDebit.getValue())						'// mod051620
			oCellCreditB.NumberFormat = oDebit.NumberFormat						'// mod051620
			oCellCreditB.HoriJustify = RJUST									'// mod051620
'			oCellDebit.String = ""
		else		'// insert above											'// mod051620
			oCellDebitB.setValue(oCellCredit.getValue())						'// mod051620
			oCellDebitB.NumberFormat = oCredit.NumberFormat						'// mod051620
			oCellDebitB.HoriJustify = RJUST		'// always right justify		'// mod051620
'			oCellCredit.String = ""
		endif	'// end bInsertBelow conditional								'// mod051620

	'// move COA account field to new; replace with 2043
		oCellAcctB = oCellAcct													'// mod051620
		oCellAcct.HoriJustify = CJUST											'// mod051620
		oCellAcct.setValue(cnSWChargeCOA)
'		oCellAcctB.setValue(2043)	'// Southwest Visa liability acct			'// mod102022
		oCellAcct.HoriJustify = CJUST

		oCellRefB.HoriJustify = CJUST
		oRefB = oCellRefB.Text
		oRefB.String = sRef
		oCellRef.HoriJustify = CJUST
	
		if bInsertBelow then													'// mod051620
			lInsertRow = lInsertRow + 1											'// mod051620
		else
			lInsertRow = lInsertRow + 2
		endif	'// end if new inserted below									'// mod051620
	
	next i	'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fInsCredRowM = iRetValue
	exit function
	
ErrorHandler:
	msgbox("fInsCredRowM - unprocessed error.")
	GoTo NormalExit

end function	'// end fInsCredRowM	10/22/22.
'/**/
'// fInsFBCredRowM.bas
'//---------------------------------------------------------------
'// fInsFBCredRowM - Insert credit entry row above all rows selected.
'//		10/22/22.	wmk.	02:27
'//---------------------------------------------------------------

public function fInsFBCredRowM(poRange As Object, pnChargeCOA) As Integer

'//	Usage.	iVar = fInsFBCredRowM(oRange, nChargeCOA))
'//
'//		oRange = CellRangeAddress of imported bank transactions
'//		nChargeCOA = charge account COA (e.g. cnFBChargeCOA)
'//
'// Entry.	user has selected a range of cells in desired row(s) to duplicate
'//			forming double entry transaction compatible with General Ledger
'//			account sheet (see Notes)
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in original E replaced with "1020"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	---------------------
'// 10/22/23.	wmk.	original code; adapted from fInsCredRowM (SW Visa).
'//	Legacy mods.
'//	7/3/20.		wmk.	adapted to function from InsRowM sub
'//	5/14/20		wmk.	adapted from InsRow to handle multiple entries
'//	5/15/20		wmk.	bug fix lInsertRow misspelled in oCellRef getbyindex
'//						add code to shift transaction string to lowercase
'//	5/16/20.	wmk.	bug fixes; if row above has centered fields, newly added
'//						row gets centered fields so force correct alignment
'//						on new line fields; truncate maximum transaction length
'//						by adding new constant and setting length; fix bug
'//						where new account number being set to value 0 if empty
'//	6/8/20.		wmk.	vars added to dims to comply with EXPLICIT.
'// 2/10/22.	wmk.	bug fix where 1020 being stored in wrong entry.
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// Buglist: setting 0 in new account field value; not shifting old
'// transaction ficld to lowercase; for debit entry should insert new
'// line below and increment by 3 next pass
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F

'// cell formating constants.

const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify
const MAXTRANSL=50	'// maximum transaction text length

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string
dim	lNewRow as long
dim lInsertRow as long

'// transaction lowercase conversion vars.							'//	051520
dim nTranslen as integer											'//	051520
dim nRightlen as integer											'//	051520
dim sNewTrans as String												'//	051520
dim sTransLC as String												'//	051520
dim nSaveCnt as integer												'//	051520

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim bInsertBelow as boolean		'// flag for deposit line insertion	'// mod051620
dim lRowCount As Long												'// mod060820
dim sStyle As String												'// mod060820
dim oTransB As Object												'// mod060820
dim oRefB As Object													'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
'	oSel = oDoc.getCurrentSelection()
'	oRange = oSel.RangeAddress
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// set row from selection information and extract date, transaction,
	'// credit amount, and COA account number cells
	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow
	lNewRow = lStartRow - 2			'// kludge new row for loop
	lInsertRow = lStartRow

	for i = 0 to lRowCount
		oCellDate = oSheet.getCellByPosition( COLDATE, lInsertRow)
		oCellTrans = oSheet.getCellByPosition( COLTRANS, lInsertRow)
		oCellDebit = oSheet.getCellByPosition( COLDEBIT, lInsertRow)
		oCellCredit = oSheet.getCellByPosition( COLCREDIT, lInsertRow)
		oCellAcct = oSheet.getCellByPosition( COLACCT, lInsertRow)
		oCellRef = oSheet.getCellByPosition( COLREF, lInsertRow)
		oDate = oCellDate.Text
		sDate = oDate.String
		sStyle = oDate.CellStyle
		lDateFormat = oDate.NumberFormat

	'// extract transaction string and eliminate excessive uppercase
	'// make IRS exception on initial string uppercase					'//	051520
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
	
		nTransLen = Len(sTrans)											'//	051520
																	'//	051520
		if Left(sTrans,3) = "IRS" then									'//	051520
			nSaveCnt = 3												'//	051520
		else															'//	051520
			nSaveCnt = 1												'//	051520
		endif	'// end IRS conditional									'//	051520
																	'//	051520
		sNewTrans = left(sTrans, nSaveCnt )	'// extract initial uppercase	'//	051520
		sTransLC = LCase(Right(sTrans, nTransLen-nSaveCnt))				'//	051520
		sTrans = sNewTrans + sTransLC									'//	051520
		sTrans = Left(sTrans,MAXTRANSL)									'// mod051620
		oTrans.String = sTrans											'// mod051620
		sStyle = oTrans.CellStyle

		'// extract reference string
		oRef = oCellRef.Text
		sRef = oRef.String

		'//	extract debit, credit, and account fields

		oDebit = oCellDebit.Text
		oCredit = oCellCredit.Text
		oAcct = oCellAcct.Text
		sDebit = oDebit.String
		sCredit = oCredit.String
		sAcct = oAcct.String

		'// set bInsertBelow flag if Debit field is non-empty

		bInsertBelow = (sDebit <> "")													'// mod051620

		if bInsertBelow then															'// mod051620
			lInsertRow = lInsertRow+1				'// increment insert row			'// mod051620
		endif																			'// mod051620
	
		oSheet.Rows.insertByIndex(lInsertRow, 1)	'// insert new row					'// mod051620

'// get contents of columns 0, 1, 3 and 4 of current selection row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4


		lNewRow = lInsertRow		'// the newly added row gets the old row number
		
		'// set up new cell objects
		oCellDateB = oSheet.getCellByPosition( COLDATE, lNewRow)
		oCellTransB = oSheet.getCellByPosition( COLTRANS, lNewRow)
		oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lNewRow)
		oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lNewRow)
		oCellAcctB = oSheet.getCellByPosition( COLACCT, lNewRow)
		oCellRefB = oSheet.getCellByPosition( COLREF, lNewRow)

		'// copy date to new row
		oCellDateB.setValue(oCellDate.getValue())
		oCellDateB.NumberFormat = oDate.NumberFormat
		oCellDateB.HoriJustify = RJUST		'// reset alignment since row above might be diff	'// mod051620

		'// duplicate transaction field
		oTransB = oCellTransB.Text
		oTransB.String = sTrans
		oCellTransB.HoriJustify = LJUST		'// left-justify since row above might be diff		'// mod051620

		'// copy old credit field to new debit field
		'// or old debit field to new credit field (insert below)

		if bInsertBelow then													'// mod051620
			oCellCreditB.setValue(oCellDebit.getValue())						'// mod051620
			oCellCreditB.NumberFormat = oDebit.NumberFormat						'// mod051620
			oCellCreditB.HoriJustify = RJUST									'// mod051620
'			oCellDebit.String = ""
		else		'// insert above											'// mod051620
			oCellDebitB.setValue(oCellCredit.getValue())						'// mod051620
			oCellDebitB.NumberFormat = oCredit.NumberFormat						'// mod051620
			oCellDebitB.HoriJustify = RJUST		'// always right justify		'// mod051620
'			oCellCredit.String = ""
		endif	'// end bInsertBelow conditional								'// mod051620

	'// move COA account field to new; replace with passed COA
		oCellAcctB = oCellAcct													'// mod051620
		oCellAcct.HoriJustify = CJUST											'// mod051620
		oCellAcct.setValue(pnChargeCOA)
'		oCellAcctB.setValue(2043)	'// Southwest Visa liability acct			'// mod102022
		oCellAcct.HoriJustify = CJUST

		oCellRefB.HoriJustify = CJUST
		oRefB = oCellRefB.Text
		oRefB.String = sRef
		oCellRef.HoriJustify = CJUST
	
		if bInsertBelow then													'// mod051620
			lInsertRow = lInsertRow + 1											'// mod051620
		else
			lInsertRow = lInsertRow + 2
		endif	'// end if new inserted below									'// mod051620
	
	next i	'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fInsFBCredRowM = iRetValue
	exit function
	
ErrorHandler:
	msgbox("fInsFBCredRowM - unprocessed error.")
	GoTo NormalExit

end function	'// end fInsFBCredRowM	10/22/23.
'/**/
'// fInsRowM.bas
'//---------------------------------------------------------------
'// fInsRowM - Insert accounting entry row above all rows selected.
'//		wmk. 11/9/22.	04:22
'//---------------------------------------------------------------

public function fInsRowM(poRange As Object, optional pnCOAacct As Integer) As Integer

'//	Usage.	iVar = fInsRowM(oRange, [nCOAAcct])
'//
'//		oRange = CellRangeAddress of imported bank transactions
'//		nCOAacct = (optional) COA account to set in transaction
'//					default is cnBankCOA
'//
'// Entry.	user has selected a range of cells in desired row(s) to duplicate
'//			forming double entry transaction compatible with General Ledger
'//			account sheet (see Notes)
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in original E replaced with "1020"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	---------------------
'// 11/9/22.	wmk.	pnCOAacct parameter added to accmmodate Southwest Visa where
'//				 transactions look like banking transactions, not credit transactions.
'// Legacy mods.
'//	7/3/20.		wmk.	adapted to function from InsRowM sub
'//	5/14/20		wmk.	adapted from InsRow to handle multiple entries
'//	5/15/20		wmk.	bug fix lInsertRow misspelled in oCellRef getbyindex
'//						add code to shift transaction string to lowercase
'//	5/16/20.	wmk.	bug fixes; if row above has centered fields, newly added
'//						row gets centered fields so force correct alignment
'//						on new line fields; truncate maximum transaction length
'//						by adding new constant and setting length; fix bug
'//						where new account number being set to value 0 if empty
'//	6/8/20.		wmk.	vars added to dims to comply with EXPLICIT.
'// 2/10/22.	wmk.	bug fix where 1020 being stored in wrong entry.
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// Buglist: setting 0 in new account field value; not shifting old
'// transaction ficld to lowercase; for debit entry should insert new
'// line below and increment by 3 next pass
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F

'// cell formating constants.

const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify
const MAXTRANSL=50	'// maximum transaction text length

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string
dim	lNewRow as long
dim lInsertRow as long

'// transaction lowercase conversion vars.							'//	051520
dim nTranslen as integer											'//	051520
dim nRightlen as integer											'//	051520
dim sNewTrans as String												'//	051520
dim sTransLC as String												'//	051520
dim nSaveCnt as integer												'//	051520

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim bInsertBelow as boolean		'// flag for deposit line insertion	'// mod051620
dim lRowCount As Long												'// mod060820
dim sStyle As String												'// mod060820
dim oTransB As Object												'// mod060820
dim oRefB As Object													'// mod060820
dim nCOAacct	As Integer		'// COA account

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	if IsMissing(pnCOAacct) then
		nCOAacct = cnBankCOA
	else
		nCOAAcct = pnCOAacct
	endif
	oDoc = ThisComponent
'	oSel = oDoc.getCurrentSelection()
'	oRange = oSel.RangeAddress
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// set row from selection information and extract date, transaction,
	'// credit amount, and COA account number cells
	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow
	lNewRow = lStartRow - 2			'// kludge new row for loop
	lInsertRow = lStartRow

	for i = 0 to lRowCount
		oCellDate = oSheet.getCellByPosition( COLDATE, lInsertRow)
		oCellTrans = oSheet.getCellByPosition( COLTRANS, lInsertRow)
		oCellDebit = oSheet.getCellByPosition( COLDEBIT, lInsertRow)
		oCellCredit = oSheet.getCellByPosition( COLCREDIT, lInsertRow)
		oCellAcct = oSheet.getCellByPosition( COLACCT, lInsertRow)
		oCellRef = oSheet.getCellByPosition( COLREF, lInsertRow)
		oDate = oCellDate.Text
		sDate = oDate.String
		sStyle = oDate.CellStyle
		lDateFormat = oDate.NumberFormat

	'// extract transaction string and eliminate excessive uppercase
	'// make IRS exception on initial string uppercase					'//	051520
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
	
		nTransLen = Len(sTrans)											'//	051520
																	'//	051520
		if Left(sTrans,3) = "IRS" then									'//	051520
			nSaveCnt = 3												'//	051520
		else															'//	051520
			nSaveCnt = 1												'//	051520
		endif	'// end IRS conditional									'//	051520
																	'//	051520
		sNewTrans = left(sTrans, nSaveCnt )	'// extract initial uppercase	'//	051520
		sTransLC = LCase(Right(sTrans, nTransLen-nSaveCnt))				'//	051520
		sTrans = sNewTrans + sTransLC									'//	051520
		sTrans = Left(sTrans,MAXTRANSL)									'// mod051620
		oTrans.String = sTrans											'// mod051620
		sStyle = oTrans.CellStyle

		'// extract reference string
		oRef = oCellRef.Text
		sRef = oRef.String

		'//	extract debit, credit, and account fields

		oDebit = oCellDebit.Text
		oCredit = oCellCredit.Text
		oAcct = oCellAcct.Text
		sDebit = oDebit.String
		sCredit = oCredit.String
		sAcct = oAcct.String

		'// set bInsertBelow flag if Debit field is non-empty

		bInsertBelow = (sDebit <> "")													'// mod051620

		if bInsertBelow then															'// mod051620
			lInsertRow = lInsertRow+1				'// increment insert row			'// mod051620
		endif																			'// mod051620
	
		oSheet.Rows.insertByIndex(lInsertRow, 1)	'// insert new row					'// mod051620

'// get contents of columns 0, 1, 3 and 4 of current selection row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4


		lNewRow = lInsertRow		'// the newly added row gets the old row number
		
		'// set up new cell objects
		oCellDateB = oSheet.getCellByPosition( COLDATE, lNewRow)
		oCellTransB = oSheet.getCellByPosition( COLTRANS, lNewRow)
		oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lNewRow)
		oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lNewRow)
		oCellAcctB = oSheet.getCellByPosition( COLACCT, lNewRow)
		oCellRefB = oSheet.getCellByPosition( COLREF, lNewRow)

		'// copy date to new row
		oCellDateB.setValue(oCellDate.getValue())
		oCellDateB.NumberFormat = oDate.NumberFormat
		oCellDateB.HoriJustify = RJUST		'// reset alignment since row above might be diff	'// mod051620

		'// duplicate transaction field
		oTransB = oCellTransB.Text
		oTransB.String = sTrans
		oCellTransB.HoriJustify = LJUST		'// left-justify since row above might be diff		'// mod051620

		'// copy old credit field to new debit field
		'// or old debit field to new credit field (insert below)

		if bInsertBelow then													'// mod051620
			oCellCreditB.setValue(oCellDebit.getValue())						'// mod051620
			oCellCreditB.NumberFormat = oDebit.NumberFormat						'// mod051620
			oCellCreditB.HoriJustify = RJUST									'// mod051620
		else		'// insert above											'// mod051620
			oCellDebitB.setValue(oCellCredit.getValue())						'// mod051620
			oCellDebitB.NumberFormat = oCredit.NumberFormat						'// mod051620
			oCellDebitB.HoriJustify = RJUST		'// always right justify		'// mod051620
		endif	'// end bInsertBelow conditional								'// mod051620

	'// move COA account field to new; replace with 1020
		oCellAcctB = oCellAcct													'// mod051620
		oCellAcct.HoriJustify = CJUST											'// mod051620
'		oCellAcct.setValue(1020)
		oCellAcctB.setValue(nCOAacct)
		oCellAcct.HoriJustify = CJUST

		oCellRefB.HoriJustify = CJUST
		oRefB = oCellRefB.Text
		oRefB.String = sRef
		oCellRef.HoriJustify = CJUST
	
		if bInsertBelow then													'// mod051620
			lInsertRow = lInsertRow + 1											'// mod051620
		else
			lInsertRow = lInsertRow + 2
		endif	'// end if new inserted below									'// mod051620
	
	next i	'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fInsRowM = iRetValue
	exit function

ErrorHandler:
	msgBox("fInsRowM - unprocessed error.")
	GoTo NormalExit

end function '// end fInsRowM		11/9/22
'/**/
'// fRectCValsM.bas
'//--------------------------------------------------------
'// fRectCValsM - Rectify values from charge card download.
'//		12/10/22.	wmk.	14:38
'//--------------------------------------------------------

public function fRectCValsM(poRange As Object) As Integer

'//	Usage.	iVar = fRectCValsM( oRange )macro RectValsM call or
'//
'//			oRange = range of credit transaction download cells
'//
'// Entry.	user has selected a cell/cells within a row or rows
'//			each row contains raw *credit* download data (see below)
'//			that has been processed to have fields in the following
'//			order:
'//			Date  Description  Debit  Credit  Account  Reference
'//			This function takes the values from the Credit column
'//			and processes them as follows:
'//			if the value is +, it stays in the Credit column
'//			if the value is -, it is inverted and moved to the Debit col
'//
'//	Exit.	row amount fields updated in to match General Ledger row
'//			in accounting spreadsheet (see below)
'//
'// Modification History.
'//	---------------------
'// 12/10/22.	wmk.	comments corrected for how +, - values handled.
'//	7/2/20.		wmk.	original code; adapted from RectValsM
'// 11/8/22.	wmk.	bug fix where dcredit not being set for Southwest
'/				 transacions, since no leading '$'; comments added.
'//
'// Notes. This is the third pass through the data. Prior to this,
'// the WFImport or ChaseImport macro will have run fFixDateM and
'//	fRectTextM to correct the date fields from strings, and convert
'// the transaction descriptions to lower case with max length 50 chars.
'// The FirstBankcard bank raw data has data in the following columns:
'//	Date Description   Amount  Category
'//
'// The SouthwestVisa raw data has the following columns:
'//	Date Desription		Amount
'//
'//	The bank data needs to be extracted to a separate sheet with the
'//	following columns
'//
'//	Date Description Debit Credit Account Ref
'//
'//	This version loops through all selected rows, rectifying values
'// ** rewritten for charge accounts v
'// if Credit column is positive, leave in place
'//   else	switch sign and move to debit column
'//	set Debit and Credit number formats to x,xxx.00;(x,xxx.00)
'//	  which is number csNumFormatDec2 in this system
'// the Ref column is centered
'// (done previously)...the Date column is changed from pure text "mm/dd/yyyy" to an
'//	  actual date value and right-justified

'// constants.

'// column index values and formatting.
'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy							'// mod051520
'const LJUST=1		'// left-justify HoriJustify						'// mod051520
const CJUST=2		'// center HoriJustify								'// mod051520
const RJUST=0		'// right-justify HoriJustify						'// mod051520
const DEC2=118		'// decimal with 2 places to right

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
dim iSheetIx as integer
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount

'// field data extraction objects (.Text or .Value) and strings
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim sDebit as string
dim sCredit as string
dim dCredit as double

dim oCellDate	As Object	'// date cell
dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

dim oCellRef	As Object	'// reference cell
dim oRef as object			'// .Text field

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long
dim lRowCount As Long												'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	'// Check that data has been moved by looking at column 0.					'// mod051520
	'// look for "" "DEBIT" "CHECK" "DSLIP" OR "CREDIT" and bail out			'// mod051520
																				'// mod051520
	oCellDate = oSheet.getCellByPosition( COLDATE, lStartRow)				'// mod051520
	sDate = oCellDate.String											'// mod052020

if 1=0 then
		'// following code only needed for Chase download data.
		if sDate = "DEBIT"  OR sDate = "DSLIP" OR sDate = "CHECK" OR _		
		 sDate = "CREDIT" then													'// mod051520
			msgbox("Sheet still in Chase Bank download column order!"+CHR(13)+CHR(10)_
				+ "Move data to new sheet, eliminating 'Details' column.")		'// mod051520
			exit function															'// mod051520
		endif	'// end not re-ordered error check								'// mod051520
endif
		
	for i = 0 to lRowCount
		lThisRow = lStartRow+i		'// set current row

		'// extract credit field properties Text and Value
		oCellCredit = oSheet.getCellByPosition(COLCREDIT, lThisRow)
		oCellDebit = oSheet.getCellByPosition(COLDEBIT, lThisRow)
		oCellRef = oSheet.getCellByPosition(COLREF, lThisRow)
		sCredit = oCellCredit.String
		if strcomp(left(sCredit,1),"-") = 0 then
		 if strcomp(mid(sCredit,2,1),"$") = 0 then		'// FB downloads use $ before values
		  sCredit= "-" & mid(sCredit,3,len(sCredit)-2)
'		  dCredit = -val(sCredit)
		 endif
		elseif strcomp(left(sCredit,1),"$") = 0 then
		 sCredit=mid(sCredit,2,len(sCredit)-1)
		 dCredit = val(sCredit)
		endif

		'// check for nonblank entry; if blank skip
		if sCredit <> "" then

'			dCredit = oCellCredit.getValue()
			dCredit = val(sCredit)
			
			if dCredit >= 0 then
				oCellCredit.setValue(dCredit)
			else
				oCellDebit.setValue(-dCredit)	'// move credit to debit column
				oCellCredit.Text.String = ""	'// clear credit column
			endif	'// end dCredit <0

			oCellCredit.NumberFormat = csNumFormatDec2
			oCellDebit.NumberFormat = csNumFormatDec2
		endif	'// end sCredit <> "" conditional

		'// center reference field and format/right-justify date
		oCellRef.HoriJustify = CJUST	'// center reference field

	next i		'// end loop on rows

	'// set Debit column width
	oSheet.Columns(COLDEBIT).Width = 2286	
	iRetValue = 0		'// normal return
	
NormalExit:
	fRectcValsM = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fRectcValsM - unprocessed error.")
	GoTo NormalExit
	
end function		'// end fRectCValsM		7/4/22.
'/**/
'// fRectTextM.bas
'//---------------------------------------------------------------
'// fRectTextM - Eliminate excessive uppercase in bank download.
'//		7/2/20.	wmk.	21:45
'//---------------------------------------------------------------

public function fRectTextM(poRange As Object) As Integer

'//	Usage.	iVar = fRectTextM(oRange)
'//
'//			oRange = range of cells containing banking transactions
'//
'//	Entry.	user has selected a range of cells in which to fix
'//			the transaction fields
'//
'//	Exit.	transaction fields in selected range are changed from all
'//			uppercase strings to strings with initial word letter
'//			uppercase, followed by lowercase
'//
'// Modification History.
'//	---------------------
'//	7/2/20.	wmk.	original code; adapted from RectTextM
'//
'// Notes. RectTextM is a utility to fix date values that have been
'// imported from bank transaction download. When importing the .csv
'// download file, Calc sets the transaction field as a text string,
'//	left-justified.
'// This sub/macro loops through the selected range and converts
'// the all uppercase strings to strings with only the first letter
'// uppercase, leaving the justification left-justified as on entry.
'// The code that does this should also be added to RectVals
'// and RectValsM, the first-pass subs/macros for processing
'// imported bank transactions.

'// constants.
const COLDATE=0		'// Date - column A
const COLTRANS=1		'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify

'// local variables.

Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellTrans as object	'// transaction description

'// field data extraction objects (.Text or .Value) and strings
dim oTrans as object		'// .Text field
dim sTrans as String		'// transaction field .String

dim nTransLen as integer	'// transaction string variables
dim sNewTrans as String
dim sTransLC as String

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long

	'// code.
	iRetValue = -1		'// abnormal return
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	'// loop on banking items
	for i = 0 to lRowCount

		lThisRow = lStartRow+i		'// set current row

		oCellTrans = oSheet.getCellByPosition(COLTRANS, lThisRow)
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
		nTransLen = Len(sTrans)
		sNewTrans = left(sTrans, 1 )	'// extract initial uppercase
		sTransLC = LCase(Right(sTrans, nTransLen-1))
		oTrans.String = sNewTrans + sTransLC
	
	next i		'// end loop on rows

	iRetValue = 0		'// normal return
	
NormalExit:
	fRectTextM = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fRectTextM - unprocessed error.")
	GoTo NormalExit
	
end function		'// end fRectTextM		7/2/20
'/**/
'// fRectValsM.bas
'//--------------------------------------------------------
'// fRectValsM - Rectify values from bank download.
'//		2/11/22.	wmk.	00:49
'//--------------------------------------------------------

public function fRectValsM(poRange As Object) As Integer

'//	Usage.	iVar = fRectValsM( oRange )macro RectValsM call or
'//
'//			oRange = range of bank transaction download cells
'//
'// Entry.	user has selected a cell/cells within a row or rows
'//			each row contains raw bank download data (see below)
'//			that has been processed to have fields in the following
'//			order:
'//			Date  Description  Debit  Credit  Account  Reference
'//			This function takes the values from the Credit column
'//			and processes them as follows:
'//			if the value is +, it is moved to the Debit column
'//			if the value is -, it is inverted and stays in Credit col
'//
'//	Exit.	row amount fields updated in to match General Ledger row
'//			in accounting spreadsheet (see below)
'//
'// Modification History.
'//	---------------------
'//	7/2/20.		wmk.	original code; adapted from RectValsM
'// 2/11/22.	wmk.	mod to get number format from format of cell ToDo.E4.
'//
'// Notes. This is the third pass through the date. Prior to this,
'// the WFImport or ChaseImport macro will have run fFixDateM and
'//	fRectTextM to correct the date fields from strings, and convert
'// the transaction descriptions to lower case with max length 50 chars.
'// The Chase bank raw data has data in the following columns:
'//	Details Date Description   Amount  Type  Balance  Reference
'//
'// The Wells Fargo bank raw data has the following columns:
'//	Date	Amount	*	Reference	Description
'//
'//	The bank data needs to be extracted to a separate sheet with the
'//	following columns
'//
'//	Date Description Debit Credit Account Ref
'//
'//	This version loops through all selected rows, rectifying values
'//
'// if Credit column is negative, switch sign and leave in place
'//   else	switch sign and move to debit column
'//	set Debit and Credit number formats to x,xxx.00;(x,xxx.00)
'//	  which is number 118 in this sheet
'// the Ref column is centered
'// the Date column is changed from pure text "mm/dd/yyyy" to an
'//	  actual date value and right-justified

'// constants.

'// column index values and formatting.
'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy							'// mod051520
'const LJUST=1		'// left-justify HoriJustify						'// mod051520
const CJUST=2		'// center HoriJustify								'// mod051520
const RJUST=0		'// right-justify HoriJustify						'// mod051520
const DEC2=118		'// decimal with 2 places to right

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
dim iSheetIx as integer
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount

'// field data extraction objects (.Text or .Value) and strings
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim sDebit as string
dim sCredit as string
dim dCredit as double

dim oCellDate	As Object	'// date cell
dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

dim oCellRef	As Object	'// reference cell
dim oRef as object			'// .Text field

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long
dim lRowCount As Long												'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	'// Check that data has been moved by looking at column 0.					'// mod051520
	'// look for "" "DEBIT" "CHECK" "DSLIP" OR "CREDIT" and bail out			'// mod051520
																				'// mod051520
	oCellDate = oSheet.getCellByPosition( COLDATE, lStartRow)				'// mod051520
	sDate = oCellDate.String											'// mod052020

		'// following code only needed for Chase download data.
		if sDate = "DEBIT"  OR sDate = "DSLIP" OR sDate = "CHECK" OR _		
		 sDate = "CREDIT" then													'// mod051520
			msgbox("Sheet still in Chase Bank download column order!"+CHR(13)+CHR(10)_
				+ "Move data to new sheet, eliminating 'Details' column.")		'// mod051520
			exit function															'// mod051520
		endif	'// end not re-ordered error check								'// mod051520
		
	'// get NumberFormat from "ToDo" cell E4
dim oToDoSheet	AS Object
dim oSheetCell	AS Object
dim iNunFormat	AS Integer
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,3)
	iNumFormat = oSheetCell.NumberFormat
		
	for i = 0 to lRowCount
		lThisRow = lStartRow+i		'// set current row

		'// extract credit field properties Text and Value
		oCellCredit = oSheet.getCellByPosition(COLCREDIT, lThisRow)
		oCellDebit = oSheet.getCellByPosition(COLDEBIT, lThisRow)
		oCellRef = oSheet.getCellByPosition(COLREF, lThisRow)
		sCredit = oCellCredit.String

		'// check for nonblank entry; if blank skip
		if sCredit <> "" then

			dCredit = oCellCredit.getValue()

if 1=1 then
			if dCredit < 0 then
				oCellCredit.setValue(-dCredit)
				oCellDebit.String = ""
			else
				oCellDebit.setValue(dCredit)	'// move credit to debit column
				oCellCredit.Text.String = ""	'// clear credit column
			endif	'// end dCredit <0
endif

if 1=0 then
			if dCredit >= 0 then
				oCellDebit.setValue(dCredit)	'// move credit to debit column
				oCellCredit.Text.String = ""	'// clear credit column
			endif
endif
			oCellCredit.NumberFormat = iNumFormat
			oCellDebit.NumberFormat = iNumFormat
		endif	'// end sCredit <> "" conditional

		'// center reference field and format/right-justify date
		oCellRef.HoriJustify = CJUST	'// center reference field

	next i		'// end loop on rows

	'// set Debit column width
	oSheet.Columns(COLDEBIT).Width = 2286	
	iRetValue = 0		'// normal return
	
NormalExit:
	fRectValsM = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fRectValsM - unprocessed error.")
	GoTo NormalExit
	
end function		'// end fRectValsM		7/3/20
'/**/
'// fsGetCellName.bas
public function fsGetCellName(piCol As Integer, piRow As Integer) AS String

'// get cell name, given column, row in current sheet.

dim iCol	As Integer
dim iRow	As Integer
dim sRetVal	As String
dim sColumn	As String
dim sRow	As String

'// Code.
	ON ERROR GOTO ErrorHandler
	iCol = piCol
	iRow = piRow
	sColumn = mid("ABCDEFGHIJKLMNOPQRSTUVWXYZ",iCol+1,1)
	sRow = trim(str(piRow+1))
	sRetVal = "$" & sColumn & "$" & sRow
	
NormalReturn:
	fsGetCellName = sRetVal
	exit function

ErrorHandler:
	msgbox("fsGetCellName - unprocessed error.")
	sRetVal = ""
	GOTO NormalReturn

end function	'// end fsGetCellName)
'/**/
