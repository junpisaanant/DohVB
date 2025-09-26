Attribute VB_Name = "modMain"
Option Explicit

Public gRuntime As Boolean

Sub main()
   gRuntime = True
   Set gErrhandler = New ErrorHandler
   
   frmMain.Show
   hwnd_frmMainmenu = frmMain.hwnd
   'frmLogin.Show vbModeless, frmMain
   
   Call Openform_Child(frmMain, , True)
End Sub
