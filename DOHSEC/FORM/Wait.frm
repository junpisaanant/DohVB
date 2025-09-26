VERSION 5.00
Begin VB.Form frmWait 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   3000
   ClientLeft      =   3360
   ClientTop       =   3300
   ClientWidth     =   7005
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3000
   ScaleWidth      =   7005
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraBody 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2115
      Left            =   180
      TabIndex        =   0
      Top             =   450
      Visible         =   0   'False
      Width           =   6645
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   2145
         Left            =   6360
         TabIndex        =   4
         Top             =   0
         Width           =   285
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   105
         Left            =   90
         TabIndex        =   3
         Top             =   30
         Width           =   2805
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   2145
         Left            =   60
         TabIndex        =   2
         Top             =   30
         Width           =   195
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   135
         Left            =   60
         TabIndex        =   1
         Top             =   2040
         Width           =   2835
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรุณารอสักครู่ ระบบกำลังติดต่อกับ Server"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   1140
         TabIndex        =   5
         Top             =   960
         Width           =   4305
      End
   End
End
Attribute VB_Name = "frmWait"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmWait"
Public mForm As Form
Public isShow As Boolean
Private mLock As clsLockUI
Private mDC As Long

Public Sub ShowWait()
   CenterForm Me
   Me.AutoRedraw = True
   SetAlwaysOnTop Me.hWnd
   DoEvents
   isShow = True
   Me.Refresh
End Sub

Public Sub HideWait()
   ResetAlwaysOnTop Me.hWnd
   isShow = False
   If Not mForm Is Nothing Then
      mForm.Enabled = True
      If Not (TypeOf mForm Is frmMain) Then
         frmMain.ZOrder 0
         mForm.ZOrder 0
      End If
   End If
   Unload Me
End Sub

Public Sub DrawTopBar()
On Error GoTo ErrHandle
   Dim i As Integer
   
   Dim pBitmap As IPictureDisp
   Dim pPicDC As Long
   Dim pWidth As Long
   
   Dim pHeight As Long
   Dim currentX As Long
   Dim currentY As Long
   
   
   Dim SkinDCT As Long
   Dim SkinDCB As Long
   Dim SkinDCL As Long
   Dim SkinDCR As Long
   Dim pCompatBmpT As Long
   Dim pCompatBmpB As Long
   Dim pCompatBmpL As Long
   Dim pCompatBmpR As Long
   Dim pW1 As Long
   Dim pH1 As Long
   
   Dim BodyWidth As Long
   Dim BodyHeight As Long
   SkinDCT = CreateCompatibleDC(mDC)
   pCompatBmpT = CreateCompatibleBitmap(mDC, Me.Width / Screen.TwipsPerPixelX, 27)
   DeleteObject SelectObject(SkinDCT, pCompatBmpT)
   
   currentY = 0
   Set pBitmap = LoadResPicture("TLC", vbResBitmap)
   pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call FXDrawPicture(SkinDCT, pPicDC, 0, currentY, pWidth, pHeight)
   currentX = pWidth
   
   pW1 = pWidth
   pH1 = pHeight
   
   BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
   Do While currentX <= BodyWidth
      Set pBitmap = LoadResPicture("TM", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCT, pPicDC, currentX, currentY, pWidth, pHeight)
      
      currentX = currentX + pWidth
   Loop
      
   Set pBitmap = LoadResPicture("TRC", vbResBitmap)
   pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call FXDrawPicture(SkinDCT, pPicDC, BodyWidth, currentY, pWidth, pHeight)
   
   currentX = pWidth
   currentY = pHeight

   Do While currentY <= 27
      Set pBitmap = LoadResPicture("ML", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCT, pPicDC, 0, currentY, pWidth, pHeight)
      currentX = pWidth
      pW1 = pWidth

      
      BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("MM", vbResBitmap)
         pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
         Call FXDrawPicture(SkinDCT, pPicDC, currentX, currentY, pWidth, pHeight)
         currentX = currentX + pWidth
      Loop
      
      Set pBitmap = LoadResPicture("MR", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCT, pPicDC, BodyWidth, currentY, pWidth, pHeight)
      currentX = pWidth

      currentY = currentY + pHeight
   Loop
   
   SkinDCL = CreateCompatibleDC(mDC)
   pCompatBmpL = CreateCompatibleBitmap(mDC, pWidth, (Me.Height / Screen.TwipsPerPixelY) - 54)
   DeleteObject SelectObject(SkinDCL, pCompatBmpL)
   
   SkinDCR = CreateCompatibleDC(mDC)
   pCompatBmpR = CreateCompatibleBitmap(mDC, pWidth, (Me.Height / Screen.TwipsPerPixelY) - 54)
   DeleteObject SelectObject(SkinDCR, pCompatBmpR)
   
   currentY = 0
   BodyHeight = (Me.Height - pHeight) / Screen.TwipsPerPixelY
   Do While currentY <= BodyHeight
      Set pBitmap = LoadResPicture("ML", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCL, pPicDC, 0, currentY, pWidth, pHeight)
      
      Set pBitmap = LoadResPicture("MR", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCR, pPicDC, 0, currentY, pWidth, pHeight)
      currentX = pWidth

      currentY = currentY + pHeight
   Loop
   
   SkinDCB = CreateCompatibleDC(mDC)
   pCompatBmpB = CreateCompatibleBitmap(mDC, Me.Width / Screen.TwipsPerPixelX, 27)
   DeleteObject SelectObject(SkinDCB, pCompatBmpB)
   
   currentY = 0
   
   pW1 = pWidth
   pH1 = pHeight
   BodyHeight = (27 / Screen.TwipsPerPixelY) + 3
   Do While currentY <= BodyHeight
      Set pBitmap = LoadResPicture("ML", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCB, pPicDC, 0, currentY, pWidth, pHeight)
      currentX = pWidth
      pW1 = pWidth

      
      BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("MM", vbResBitmap)
         pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
         Call FXDrawPicture(SkinDCB, pPicDC, currentX, currentY, pWidth, pHeight)
         currentX = currentX + pWidth
      Loop
      
      Set pBitmap = LoadResPicture("MR", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCB, pPicDC, BodyWidth, currentY, pWidth, pHeight)
      currentX = pWidth

      currentY = currentY + pHeight
   Loop
   
   Set pBitmap = LoadResPicture("BLC", vbResBitmap)
   pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call FXDrawPicture(SkinDCB, pPicDC, 0, BodyHeight, pWidth, pHeight)
   currentX = pWidth
   
   BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
   Do While currentX <= BodyWidth
      Set pBitmap = LoadResPicture("BM", vbResBitmap)
      pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call FXDrawPicture(SkinDCB, pPicDC, currentX, BodyHeight, pWidth, pHeight)
      
      currentX = currentX + pWidth
   Loop
      
   Set pBitmap = LoadResPicture("BRC", vbResBitmap)
   pPicDC = FXLoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call FXDrawPicture(SkinDCB, pPicDC, BodyWidth, BodyHeight, pWidth, pHeight)
   
   
   Call FXDrawPicture(mDC, SkinDCT, 0, 0, Me.Width / Screen.TwipsPerPixelX, 27)
   Call FXDrawPicture(mDC, SkinDCL, 0, 27, pWidth, (Me.Height / Screen.TwipsPerPixelY) - 54)
   Call FXDrawPicture(mDC, SkinDCR, (Me.Width / Screen.TwipsPerPixelX) - pWidth, 27, pWidth, (Me.Height / Screen.TwipsPerPixelY) - 54)
   Call FXDrawPicture(mDC, SkinDCB, 0, (Me.Height / Screen.TwipsPerPixelY) - 27, Me.Width / Screen.TwipsPerPixelX, 27)
   If Not pBitmap Is Nothing Then
      DeleteObject pBitmap
   End If
   DeleteObject pCompatBmpT
   DeleteObject pCompatBmpB
   DeleteObject pCompatBmpL
   DeleteObject pCompatBmpR
   DeleteDC SkinDCT
   DeleteDC SkinDCB
   DeleteDC SkinDCL
   DeleteDC SkinDCR
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawTopBar")
   Err.Raise gErrhandler.LastErrNo, "DrawTopBar", gErrhandler.LastErrMsg
End Sub

Private Sub DrawTopBarAddHook()
On Error GoTo ErrHandle
   'If gRuntime Then
   '   gPrevProc = SetWindowLong(Me.hwnd, GWL_WNDPROC, AddressOf TopBarWindowProc)
   'End If
   Call DrawTopBar
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawTopBarAddHook")
   Err.Raise gErrhandler.LastErrNo, "DrawTopBarAddHook", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
   fraBody.Visible = True
   
End Sub

Private Sub Form_Load()
   Set mLock = New clsLockUI
   Me.Move -5000, -5000
   mDC = Me.hdc
   Call DrawTopBarAddHook
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set frmWait = Nothing
End Sub

