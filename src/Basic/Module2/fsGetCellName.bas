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
