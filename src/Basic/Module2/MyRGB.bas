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
