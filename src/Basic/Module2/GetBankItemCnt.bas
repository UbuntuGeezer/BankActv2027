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
