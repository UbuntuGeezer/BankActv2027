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
