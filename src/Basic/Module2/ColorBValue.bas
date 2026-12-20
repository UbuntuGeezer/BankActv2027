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
