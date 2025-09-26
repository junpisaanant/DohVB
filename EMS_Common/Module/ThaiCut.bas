Attribute VB_Name = "modThaiCut"
' ================================================
'
' Copyright (c) Smart Office Ltd., 2002
'
' Name:     ThaiCut.bas
' Author:   Suwit Sangwalwachiraporn
' Date:     5 Feb 2002
' Requires:
'   1) ErrorHandler.cls
' Functions:
'   1) Function ThaiCut
'        This function requires you to pass a text box as parameter, so
'      you need to have a dedicated text box on your form to this purpose.
'      The text box must set the following properties:
'         TextBox1.BorderStyle = 0
'         TextBox1.Multiline = True
'         TextBox1.ScrollBars = 0
'         TextBox1.Font = <Your desired font>
' Revision:
' ================================================

Option Explicit

Const MODULE_NAME = "ThaiCut"

Private Const EM_GETLINECOUNT = &HBA
Private Const EM_LINEINDEX = &HBB
Private Const EM_LINELENGTH = &HC1

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
   ByVal hwnd As Long, _
   ByVal wMsg As Long, _
   ByVal wParam As Long, _
   lParam As Any) As Long

Function ThaiCut(ctl As textbox, txt As String, ByVal Width As Long, Optional pIsfrom As Boolean = False, Optional adj As Double = 0) As String
'Comments on the width parameter:
'  The width parameter you pass into this function will use to set the width of the text box,
'so the measurment of width depending on form setting or container control (if you place the
'text box on container control rather than form). Please beware about this.
   On Error GoTo ErrorHandler
   Const FUNC_NAME = "ThaiCut"
   Dim hwnd As Long
   Dim sel_start As Long
   Dim sel_length As Long
   Dim s As String
   Dim i As Long
   Dim n As Long
   If pIsfrom Then
      ctl.Width = Width
      ctl.Text = txt
      hwnd = ctl.hwnd
      n = SendMessage(hwnd, EM_GETLINECOUNT, 0, ByVal 0&)
      For i = 0 To n - 1
         sel_start = SendMessage(hwnd, EM_LINEINDEX, i, ByVal 0&)
         sel_length = SendMessage(hwnd, EM_LINELENGTH, sel_start, ByVal 0&)
         If i > 0 Then s = s & vbCrLf
         s = s & Mid$(ctl, sel_start + 1, sel_length)
      Next
      ctl.Text = ""
      ThaiCut = s
   Else
' ############## For font TH_SarabunPSK #################
      If adj = 0 Then
         Call Default_Adj(ctl, Width)
      Else
         'Manual ADJ
         ctl.Width = Round(Width * adj)
      End If

      ctl.Text = txt
      hwnd = ctl.hwnd
      n = SendMessage(hwnd, EM_GETLINECOUNT, 0, ByVal 0&)
      For i = 0 To n - 1
         sel_start = SendMessage(hwnd, EM_LINEINDEX, i, ByVal 0&)
         sel_length = SendMessage(hwnd, EM_LINELENGTH, sel_start, ByVal 0&)
         If i > 0 Then s = (s) & vbCrLf
         s = s & Mid$(ctl, sel_start + 1, sel_length)
      Next
      ctl.Text = ""
      ThaiCut = s
   
   End If
   
   Exit Function
ErrorHandler:
   Call gErrhandler.LogError(MODULE_NAME, FUNC_NAME)
   'Call Err.Raise(gErrHandler.LastErrNo, , gErrHandler.LastErrNo)
End Function

Private Function Default_Adj(ctl As textbox, ByRef Width As Long) As Boolean
On Error GoTo ErrHandle

      If Width >= 15300 Then
         ctl.Width = Round(Width * 0.98)
      ElseIf Width >= 15000 Then
         ctl.Width = Round(Width)
      ElseIf Width >= 10000 Then
         If ctl.FontBold Then
            ctl.Width = Round(Width * 0.95)
         Else
            ctl.Width = Round(Width * 0.98)
         End If
      ElseIf Width >= 9000 Then
         ctl.Width = Round(Width) * 0.8
      ElseIf Width >= 7000 Then
         ctl.Width = Round(Width * 0.95)
      ElseIf Width >= 6000 Then
         ctl.Width = Round(Width * 0.97)
      ElseIf Width >= 4200 Then
         ctl.Width = Round(Width)
      ElseIf Width >= 4000 Then
         ctl.Width = Round(Width)
      ElseIf Width >= 3400 Then
         ctl.Width = Round(Width)
      ElseIf Width >= 3000 Then
         ctl.Width = Round(Width * 0.96)
      ElseIf Width >= 2500 Then
         ctl.Width = Round(Width * 1.2)
      ElseIf Width >= 2100 Then
         ctl.Width = Round(Width * 0.98)
      ElseIf Width >= 2000 Then
         ctl.Width = Round(Width * 0.95)
      ElseIf Width >= 1900 Then
         ctl.Width = Round(Width)
      ElseIf Width >= 1800 Then
         ctl.Width = Round(Width * 0.93)
      ElseIf Width >= 1700 Then
         ctl.Width = Round(Width)
      ElseIf Width >= 1600 Then
         ctl.Width = Round(Width * 0.92)
      ElseIf Width >= 1500 Then
         ctl.Width = Round(Width * 0.87)
      ElseIf Width >= 1400 Then
         If ctl.FontBold Then
            ctl.Width = Round(Width)
         Else
            ctl.Width = Round(Width * 0.92)
         End If
      ElseIf Width >= 1350 Then
         ctl.Width = Round(Width * 0.95)
      ElseIf Width >= 1300 Then
         ctl.Width = Round(Width * 0.89)
      ElseIf Width >= 1200 Then
         ctl.Width = Round(Width * 0.94)
      ElseIf Width >= 1100 Then
         ctl.Width = Round(Width * 1.5)
      ElseIf Width >= 1000 Then
         ctl.Width = Round(Width * 0.92)
      ElseIf Width >= 700 Then
         ctl.Width = Round(Width * 0.8)
      ElseIf Width >= 600 Then
         ctl.Width = Round(Width * 0.7)
      ElseIf Width >= 450 Then
         ctl.Width = Round(Width * 0.7)
      ElseIf Width >= 300 Then
         ctl.Width = Round(Width * 0.5)
      Else
         ctl.Width = Width
      End If
      
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Default_Adj")
   Err.Raise gErrhandler.LastErrNo, "Default_Adj", gErrhandler.LastErrMsg
End Function






' ############## For font Cordia New
'      If Width >= 9000 Then
'         ctl.Width = Round(Width * 0.9)
'      ElseIf Width >= 7000 Then
'         ctl.Width = Round(Width * 0.86)
'      ElseIf Width >= 4200 Then
'         ctl.Width = Round(Width * 0.92)
'      ElseIf Width >= 4000 Then
'         ctl.Width = Round(Width * 0.9)
'      ElseIf Width >= 3400 Then
'         ctl.Width = Round(Width)
'      ElseIf Width >= 2500 Then
'         ctl.Width = Round(Width * 0.89)
'      ElseIf Width >= 1900 Then
'         ctl.Width = Round(Width * 0.9)
'      ElseIf Width >= 1700 Then
'         ctl.Width = Round(Width * 0.85)
'      ElseIf Width >= 1600 Then
'         ctl.Width = Round(Width * 0.8)
'      ElseIf Width >= 1100 Then
'         ctl.Width = Round(Width * 0.85)
'      ElseIf Width >= 1000 Then
'         ctl.Width = Round(Width * 0.96)
'      ElseIf Width >= 450 Then
'         If Width > 700 Then
'            ctl.Width = Round(Width * 0.98)
'         Else
'            ctl.Width = Round(Width * 0.7)
'         End If
'      ElseIf Width >= 300 Then
'         ctl.Width = Round(Width)
'      Else
'         ctl.Width = Width
'      End If
