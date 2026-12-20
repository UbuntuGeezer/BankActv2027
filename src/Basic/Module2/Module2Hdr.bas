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
