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
