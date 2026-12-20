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
