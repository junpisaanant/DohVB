VERSION 5.00
Begin VB.UserControl SmartCommand 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   585
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1605
   FillColor       =   &H00FFFFFF&
   ScaleHeight     =   585
   ScaleWidth      =   1605
   Begin VB.PictureBox Command1 
      BorderStyle     =   0  'None
      Height          =   585
      Left            =   0
      ScaleHeight     =   585
      ScaleWidth      =   1605
      TabIndex        =   0
      Top             =   0
      Width           =   1605
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Label1"
         Height          =   195
         Left            =   540
         TabIndex        =   1
         Top             =   180
         Width           =   465
      End
   End
End
Attribute VB_Name = "SmartCommand"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const mInitBorderWidth = 1
Private mActiveIndex As Long

Private mCaptionAlignment As AlignmentConstants
Private mBackColor As OLE_COLOR

Private mDisableCaptionColor As OLE_COLOR
Private mCaptionColor As OLE_COLOR

Private mCaption As String
Private mCaptionFont As Font
Private mEnabled As Boolean

Private mPrevProc As Long

Private Const mFocusLineWidth = 40
Event Click()
Private Const MODULE_NAME As String = "usrCommand"
Private mLock As clsLockUI
Private mHotKey As Integer
Private mCancel As Boolean

Private Const MOD_ALT = &H1
Private Const MOD_CONTROL = &H2
Private Const MOD_SHIFT = &H4
Private Const PM_REMOVE = &H1
Private Const WM_HOTKEY = &H312

Private mHookOnForm As Boolean

Public Property Let HookOnForm(pValue As Boolean)
   mHookOnForm = pValue
   PropertyChanged "HookOnForm"
   Refresh_UserControl
End Property

Public Property Get HookOnForm() As Boolean
   HookOnForm = mHookOnForm
End Property

Public Property Get PrevProc() As Long
   PrevProc = mPrevProc
End Property

Public Property Let PrevProc(pValue As Long)
   mPrevProc = pValue
End Property

Public Property Get hWnd() As Long
   hWnd = Command1.hWnd
End Property

Public Property Let Enabled(pValue As Boolean)
   mEnabled = pValue
   PropertyChanged "Enabled"
   Refresh_UserControl
End Property

Public Property Get Enabled() As Boolean
   Enabled = mEnabled
End Property


Public Property Let Caption(pValue As String)
   mCaption = pValue
   PropertyChanged "Caption"
   Refresh_UserControl
End Property

Public Property Get Caption() As String
   Caption = mCaption
End Property


Public Property Let HotKey(pValue As KeyCodeConstants)
   mHotKey = pValue
   PropertyChanged "HotKey"
End Property

Public Property Get HotKey() As KeyCodeConstants
   HotKey = mHotKey
End Property

Public Property Let CaptionAlignment(pValue As AlignmentConstants)
   mCaptionAlignment = pValue
   PropertyChanged "CaptionAlignment"
   Refresh_UserControl
End Property

Public Property Get CaptionAlignment() As AlignmentConstants
   CaptionAlignment = mCaptionAlignment
End Property

Public Property Set CaptionFont(pValue As Font)
   Set Command1.Font = pValue
   
   Set mCaptionFont = pValue
   PropertyChanged "CaptionFont"
End Property

Public Property Get CaptionFont() As Font
    Set CaptionFont = mCaptionFont
End Property

Public Property Let CaptionColor(pValue As OLE_COLOR)
   mCaptionColor = pValue
   PropertyChanged "CaptionColor"
   Refresh_UserControl
End Property

Public Property Get CaptionColor() As OLE_COLOR
   CaptionColor = mCaptionColor
End Property

Public Property Let DisableCaptionColor(pValue As OLE_COLOR)
   mDisableCaptionColor = pValue
   PropertyChanged "DisableCaptionColor"
   Refresh_UserControl
End Property

Public Property Get DisableCaptionColor() As OLE_COLOR
   DisableCaptionColor = mDisableCaptionColor
End Property

Public Sub DoClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   RaiseEvent Click
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "DoClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   RaiseEvent Click
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command1_GotFocus()
   Dim R As RECT
   Call SetRect(R, 1.5 * mFocusLineWidth / (Screen.TwipsPerPixelX), 1.5 * mFocusLineWidth / Screen.TwipsPerPixelY, (Command1.Width - (1.5 * mFocusLineWidth)) / Screen.TwipsPerPixelX, (Command1.Height - (1.5 * mFocusLineWidth)) / Screen.TwipsPerPixelY)
   DrawFocusRect GetDC(Command1.hWnd), R
End Sub

Private Sub Command1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = mHotKey Then
      RaiseEvent Click
   End If
End Sub

Private Sub Command1_KeyPress(KeyAscii As Integer)
   If KeyAscii = vbKeyReturn Then
      RaiseEvent Click
   End If
End Sub

Private Sub Command1_LostFocus()
   Call DrawImageB(Command1.hWnd, gCommandType.tNormal)
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   If mEnabled Then
      Call DrawImageB(Command1.hWnd, gCommandType.tMouseDown)
   End If
End Sub

Private Sub Command1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
   If mEnabled Then
      Call DrawImageB(Command1.hWnd, gCommandType.tNormal)
   End If
End Sub

Private Sub Label1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   RaiseEvent Click
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Label1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub UserControl_Initialize()
   Set mCaptionFont = Font
   Set mLock = New clsLockUI
End Sub

Private Sub UserControl_InitProperties()
   mEnabled = True
   mDisableCaptionColor = &H404040
   mCaptionColor = vbBlack
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
   mHotKey = val(PropBag.ReadProperty("HotKey", 0))
   mHookOnForm = PropBag.ReadProperty("HookOnForm", False)
   mCaption = PropBag.ReadProperty("Caption", "Caption")
   mCaptionAlignment = PropBag.ReadProperty("CaptionAlignment", vbCenter)
   mCaptionColor = PropBag.ReadProperty("CaptionColor", &H404040)
   Set mCaptionFont = PropBag.ReadProperty("CaptionFont", Command1.Font)
   mDisableCaptionColor = PropBag.ReadProperty("DisableCaptionColor", &HE0E0E0)
   mEnabled = PropBag.ReadProperty("Enabled", True)
   Call Refresh_UserControl
End Sub

Private Sub UserControl_Show()
   Dim ret As Long
   Refresh_UserControl
   Call DrawImage
End Sub

Private Sub UserControl_Terminate()
   Call SetWindowLong(Command1.hWnd, GWL_WNDPROC, mPrevProc)
   Set mLock = Nothing
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   If mHotKey = 0 Then
      Call PropBag.WriteProperty("HotKey", "")
   Else
      Call PropBag.WriteProperty("HotKey", mHotKey)
   End If
   Call PropBag.WriteProperty("HookOnForm", mHookOnForm)
   Call PropBag.WriteProperty("Caption", mCaption)
   Call PropBag.WriteProperty("CaptionAlignment", mCaptionAlignment)
   Call PropBag.WriteProperty("CaptionColor", mCaptionColor)
   Call PropBag.WriteProperty("CaptionFont", mCaptionFont)
   Call PropBag.WriteProperty("DisableCaptionColor", mDisableCaptionColor, &H404040)
   Call PropBag.WriteProperty("Enabled", mEnabled, True)
   Refresh_UserControl
End Sub

Private Sub Refresh_UserControl()
   Set Command1.Font = mCaptionFont
   Set Label1.Font = mCaptionFont
   Command1.Width = UserControl.Width
   Command1.Height = UserControl.Height
   Command1.Left = 0
   Label1.Caption = mCaption
   Label1.Move (UserControl.Width - Label1.Width) / 2, (UserControl.Height - Label1.Height) / 2
   Label1.Visible = True
End Sub


Private Sub UserControl_Resize()
   Call Refresh_UserControl
End Sub

Public Sub DrawImageB(pHwnd As Long, Optional pType As Long)
On Error GoTo ErrHandle
   Dim ControlLenght As Long
   Dim pBitmap As IPictureDisp
   Dim pPicDC As Long
   Dim pWidth As Long
   
   Dim pTmpWidth As Long
   Dim pTmpDC As Long
   
   Dim pHeight As Long
   Dim currentX As Long
   Dim currentY As Long
   
   
   Dim SkinDC As Long
   Dim pCompatBmp As Long
   
   Dim pColor As OLE_COLOR
   
   Dim pW1 As Long
   Dim pH1 As Long
   
   Dim BodyWidth As Long
   Dim BodyHeight As Long
   
   Dim pDC As Long
   Label1.Visible = False

   pDC = GetDC(pHwnd)
   If pType <= 0 Then
      If mEnabled Then
         pType = gCommandType.tNormal
      Else
         pType = gCommandType.tDisableDown
      End If
   End If
   
   SkinDC = CreateCompatibleDC(pDC)
   pCompatBmp = CreateCompatibleBitmap(pDC, Command1.Width / Screen.TwipsPerPixelX, Command1.Height / Screen.TwipsPerPixelY)
   DeleteObject SelectObject(SkinDC, pCompatBmp)
   If pType = 1 Then
      currentY = 0
      
      Set pBitmap = LoadResPicture("TLCN", vbResBitmap)
      
      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
      
      currentX = pWidth
      pW1 = pWidth
      pH1 = pHeight
      
      BodyWidth = (Command1.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("TMN", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
         
         currentX = currentX + pWidth
      Loop
         
      Set pBitmap = LoadResPicture("TRCN", vbResBitmap)
      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
      
      currentX = pWidth
      currentY = pHeight
      
      BodyHeight = (Command1.Height / Screen.TwipsPerPixelY) - pH1
      Do While currentY <= BodyHeight
         Set pBitmap = LoadResPicture("MLN", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
         currentX = pWidth
         pW1 = pWidth
         
         BodyWidth = (Command1.Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("MMN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
            currentX = currentX + pWidth
         Loop
         
         Set pBitmap = LoadResPicture("MRN", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
         currentX = pWidth
         
         currentY = currentY + pHeight
      Loop
      
      Set pBitmap = LoadResPicture("BLCN", vbResBitmap)

      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, 0, BodyHeight, pWidth, pHeight)

      currentX = pWidth
      BodyWidth = (Command1.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("BMN", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, BodyHeight, pWidth, pHeight)

         currentX = currentX + pWidth
      Loop
      
      Set pBitmap = LoadResPicture("BRCN", vbResBitmap)

      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, BodyHeight, pWidth, pHeight)
      
   ElseIf pType = 0 Then
      
      currentY = 0
      
      Set pBitmap = LoadResPicture("TLC", vbResBitmap)
      
      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
      
      currentX = pWidth
      pW1 = pWidth
      pH1 = pHeight
      
      BodyWidth = (Command1.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("TM", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
         
         currentX = currentX + pWidth
      Loop
         
      Set pBitmap = LoadResPicture("TRC", vbResBitmap)
      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
      
      currentX = pWidth
      currentY = pHeight
      
      BodyHeight = (Command1.Height / Screen.TwipsPerPixelY) - pH1
      Do While currentY <= BodyHeight
         Set pBitmap = LoadResPicture("ML", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
         currentX = pWidth
         pW1 = pWidth
         
         BodyWidth = (Command1.Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("MM", vbResBitmap)
            pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
            currentX = currentX + pWidth
         Loop
         
         Set pBitmap = LoadResPicture("MR", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
         currentX = pWidth
         
         currentY = currentY + pHeight
      Loop
      
      Set pBitmap = LoadResPicture("BLC", vbResBitmap)

      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, 0, BodyHeight, pWidth, pHeight)

      currentX = pWidth
      BodyWidth = (Command1.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("BM", vbResBitmap)
         pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, BodyHeight, pWidth, pHeight)

         currentX = currentX + pWidth
      Loop
      
      Set pBitmap = LoadResPicture("BRC", vbResBitmap)

      pPicDC = modSkin.LoadPicture(pDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, BodyHeight, pWidth, pHeight)
   End If
   Call modSkin.DrawPicture(pDC, SkinDC, 0, 0, Command1.Width, Command1.Height)
   
   
   mCaptionFont.Bold = True
   If mEnabled Then
      pColor = mCaptionColor
   Else
      pColor = mDisableCaptionColor
   End If
   Call DrawTxt(pDC, Command1.Width / Screen.TwipsPerPixelX, Command1.Height / Screen.TwipsPerPixelY, mCaption, mCaptionFont, pColor, vbLeftJustify)
   If Not pBitmap Is Nothing Then
      DeleteObject pBitmap
   End If
   
   DeleteObject pCompatBmp
   DeleteDC SkinDC
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawImageB")
   Err.Raise gErrhandler.LastErrNo, "DrawImageB", gErrhandler.LastErrMsg
   Resume
End Sub

Public Sub DrawImage()
On Error GoTo ErrHandle
   Dim i As Integer
   Dim ControlLenght As Long
   Dim pBitmap As IPictureDisp
   Dim pTmpWidth As Long
   Dim pWidth As Long
   Dim pPicDC As Long
   Dim pTmpDC As Long
   Dim pHeight As Long
   Dim currentX As Long
   Dim currentY As Long
   Dim wParam As Long
   Dim lParam As Long
   Dim oldProc As Long
   If gRuntime Then
      Call DrawImageB(Command1.hWnd, gCommandType.tNormal)
      If mHookOnForm Then
         mPrevProc = SetWindowLong(Command1.hWnd, GWL_WNDPROC, AddressOf FCommandWindowProc)
      Else
         mPrevProc = SetWindowLong(Command1.hWnd, GWL_WNDPROC, AddressOf CommandWindowProc)
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawImage")
   Err.Raise gErrhandler.LastErrNo, "DrawImage", gErrhandler.LastErrMsg
End Sub
