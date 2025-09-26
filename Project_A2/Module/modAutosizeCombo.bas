Attribute VB_Name = "modAutosizeCombo"
Option Explicit

Private Const MODULE_NAME As String = "modAutosizeCombo"

'**************************************
'Windows API/Global Declarations for :Autosize combobox
'**************************************
'Place this code in a module
'API declares
Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" _
   (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function DrawText Lib "user32" Alias "DrawTextA" _
   (ByVal hdc As Long, ByVal lpStr As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long) As Long
Private Declare Function LockWindowUpdate Lib "user32" _
   (ByVal hWndLock As Long) As Long
Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
   (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long

'constants
Const CB_SHOWDROPDOWN = &H14F
Const CB_FINDSTRING = &H14C
Const CB_GETLBTEXTLEN = &H149
Const CB_GETDROPPEDWIDTH = &H15F
Const CB_SETDROPPEDWIDTH = &H160
Private Const DT_CALCRECT = &H400
'Types
Private Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type
Private Type SIZE
   cx As Long
   cy As Long
End Type

'**************************************
' Name: Autosize combobox
' Description:Auto resizes a combobox. Can be made to resize a listbox by changing the declaration in the AutoSizeBox function.
' commented fairly well. This is based off of some code by Alok Sathaye found on allapi.net.
' By: Pat Sinclair
'
' Inputs:Pass it the name of the combobox and a boolean value, if you want to size the box or just the drop down.
'
' Returns:Returns boolean true if successful
'
' Side Effects:In order to resize the entire box you have to put a call to this code in the comboboxes lostfocus event. And set the boolean "sizebox" to true.
'
'This code is copyrighted and has' limited warranties.Please see http://www.Planet-Source-Code.com/vb/scripts/ShowCode.asp?txtCodeId=35425&lngWId=1'for details.'**************************************

Public Function AutoSizeBox(cboSize As ComboBox, blSizeBox As Boolean) As Boolean
   'Dimension variables
   Dim lngRet As Long
   Dim rectCboText As RECT
   Dim lngParentHDC As Long
   Dim lngListCount As Long
   Dim lngCounter As Long
   Dim lngTempWidth As Long
   Dim lngWidth As Long
   Dim strSavedFont As String
   Dim sngSavedSize As Single
   Dim blnSavedBold As Boolean
   Dim blnSavedItalic As Boolean
   Dim blnSavedUnderline As Boolean
   Dim blnFontSaved As Boolean
   Dim iSize As Integer
   Dim sText As String
   On Error GoTo ErrHandle
   
   'Grab the combobox handle and list count
   lngParentHDC = cboSize.Parent.hdc
   lngListCount = cboSize.ListCount
   'if no handle or empty list outta here
   If lngParentHDC = 0 Or lngListCount = 0 Then Exit Function
   'Save fonts, etc. to the parent object (form), for testing lengths with the API
   
   With cboSize.Parent
      strSavedFont = .FontName
      sngSavedSize = .FontSize
      blnSavedBold = .FontBold
      blnSavedItalic = .FontItalic
      blnSavedUnderline = .FontUnderline
      .FontName = cboSize.FontName
      .FontSize = cboSize.FontSize
      .FontBold = cboSize.FontBold
      .FontItalic = cboSize.FontItalic
      .FontUnderline = cboSize.FontItalic
   End With
   
   blnFontSaved = True
   
   'Get the width of the widest item
   For lngCounter = 0 To lngListCount
      DrawText lngParentHDC, cboSize.List(lngCounter), -1, rectCboText, DT_CALCRECT
      'Add 10 to the the number as a margin
      lngTempWidth = rectCboText.Right - rectCboText.Left + 10
      If (lngTempWidth > lngWidth) Then
      lngWidth = lngTempWidth
      End If
   Next
   lngWidth = (lngWidth) * Screen.TwipsPerPixelX
   'make sure it isn't bigger than the screen
   If lngWidth > Screen.Width - 20 Then lngWidth = Screen.Width - 20
   
   'Set the width of our combobox
   If blSizeBox Then
      'resize entire box (make all of selection viewable) add 225 to move the drop control out of the way of the text
      cboSize.Width = lngWidth + 225
   Else
   'resize dropdown only
   SendMessage cboSize.hwnd, CB_SETDROPPEDWIDTH, (lngWidth / Screen.TwipsPerPixelX), 0&
   End If
   'return true (success)
   AutoSizeBox = True
   Exit Function
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AutoSizeBox")
   err.Raise gErrhandler.LastErrNo, "AutoSizeBox", gErrhandler.LastErrMsg

   On Error Resume Next
   Debug.Print err.Number
   If blnFontSaved Then
   '  return the stored values on error
      With cboSize.Parent
         .FontName = strSavedFont
         .FontSize = sngSavedSize
         .FontUnderline = blnSavedUnderline
         .FontBold = blnSavedBold
         .FontItalic = blnSavedItalic
      End With
   End If
End Function
