Attribute VB_Name = "modFormFx"
Option Explicit

Private Const MODULE_NAME = "modFormFx"

Public Sub CenterForm(frm As Form)
On Error GoTo ErrHandle
   frm.Move (Screen.Width - frm.Width) \ 2, (Screen.Height - frm.Height) \ 2
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "CenterForm")
    Err.Raise gErrhandler.LastErrNo, "CenterForm", gErrhandler.LastErrMsg
End Sub

Sub SetAlwaysOnTop(ByVal hWnd As Long)
   Call SetWindowPos(hWnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Sub ResetAlwaysOnTop(ByVal hWnd As Long)
   Call SetWindowPos(hWnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE)
End Sub

Public Function FXLoadPicture(pDC As Long, pBitmap As IPictureDisp, pWidth As Long, pHeight As Long) As Long
   Dim pPicDC As Long
   
   Dim pBitmaphdc As Long
   Dim pBitmapData As BITMAP
   
   pPicDC = CreateCompatibleDC(pDC)
   pBitmaphdc = SelectObject(pPicDC, pBitmap)
   
   GDIGetObject pBitmap, Len(pBitmapData), pBitmapData
   
   pWidth = pBitmapData.bmWidth
   pHeight = pBitmapData.bmHeight
   
   FXLoadPicture = pPicDC
   DeleteDC pBitmaphdc
   DeleteObject pBitmap
End Function

Public Sub FXDrawPicture(pDC As Long, pPicDC As Long, pX As Long, pY As Long, pWidth As Long, pHeight As Long)
   Call BitBlt(pDC, pX, pY, pWidth, pHeight, pPicDC, 0, 0, SRCCOPY)
   DeleteDC pPicDC
End Sub

