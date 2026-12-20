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
