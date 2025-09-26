VERSION 5.00
Begin VB.Form frmRegister 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "โปรแกรมติดตั้งค่าเริ่มต้น"
   ClientHeight    =   5400
   ClientLeft      =   3315
   ClientTop       =   0
   ClientWidth     =   7890
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   7890
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   4335
      Left            =   270
      TabIndex        =   7
      Top             =   480
      Width           =   7230
      Begin VB.TextBox txtRegister 
         Height          =   315
         Index           =   2
         Left            =   2460
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   1770
         Width           =   2715
      End
      Begin VB.TextBox txtRegister 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Index           =   0
         Left            =   2460
         PasswordChar    =   "*"
         TabIndex        =   0
         Top             =   750
         Width           =   2715
      End
      Begin VB.CommandButton cmdRegister 
         Caption         =   "ลงทะเบียน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2310
         MouseIcon       =   "frmRegister.frx":0000
         MousePointer    =   99  'Custom
         TabIndex        =   5
         Top             =   3720
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancle 
         Caption         =   "&ยกเลิก"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   3690
         MouseIcon       =   "frmRegister.frx":030A
         MousePointer    =   99  'Custom
         TabIndex        =   6
         Top             =   3720
         Width           =   1215
      End
      Begin VB.TextBox txtRegister 
         Height          =   315
         IMEMode         =   3  'DISABLE
         Index           =   1
         Left            =   2460
         Locked          =   -1  'True
         TabIndex        =   1
         Top             =   1260
         Width           =   2715
      End
      Begin VB.TextBox txtRegister 
         Height          =   495
         IMEMode         =   3  'DISABLE
         Index           =   4
         Left            =   2460
         MaxLength       =   250
         MultiLine       =   -1  'True
         TabIndex        =   4
         Top             =   2730
         Width           =   2715
      End
      Begin VB.TextBox txtRegister 
         Height          =   315
         Index           =   3
         Left            =   2460
         MaxLength       =   3
         TabIndex        =   3
         Top             =   2250
         Width           =   735
      End
      Begin VB.Label lblItem 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Key :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   1980
         TabIndex        =   15
         Top             =   810
         Width           =   435
      End
      Begin VB.Label lblHead 
         BackStyle       =   0  'Transparent
         Caption         =   "กรุณากรอกข้อมูล แล้วกดปุ่มติดตั้ง"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1920
         TabIndex        =   14
         Top             =   240
         Width           =   3735
      End
      Begin VB.Label lblItem 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   3
         Left            =   1545
         TabIndex        =   13
         Top             =   2310
         Width           =   870
      End
      Begin VB.Label lblItem 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Computer Name :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   2
         Left            =   960
         TabIndex        =   12
         Top             =   1830
         Width           =   1455
      End
      Begin VB.Label lblItem 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MAC Address :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   1170
         TabIndex        =   11
         Top             =   1350
         Width           =   1245
      End
      Begin VB.Label lblItem 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   4
         Left            =   1560
         TabIndex        =   10
         Top             =   2790
         Width           =   840
      End
      Begin VB.Label lblDetail2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(ระบุรายละเอียดสถานที่ตั้งเครื่อง / ฝ่าย / งาน / รายละเอียดอื่นๆ)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   900
         TabIndex        =   9
         Top             =   3330
         Width           =   4950
      End
      Begin VB.Label lblDetail1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(ระบุรหัสหน่วยงาน 3 หลัก)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3360
         TabIndex        =   8
         Top             =   2310
         Width           =   2055
      End
   End
End
Attribute VB_Name = "frmRegister"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmRegistries"
Private Const Serial = "Hyhawruamiride"
Private Const CN_ADMIN = "ADMIN"
Private mLock As clsLockUI
Private mDC As Long
Private mCaption As String
Public mCancel As Boolean
Private mDraw As Boolean
Private mForceChange As Boolean
Private gMsgReturn As String
Private gServer As String
Private gPort As String
Private gDatabase As String
Private gUser As String
Private gPass As String
Private mMacAddress As String
Private mComputerName As String
Private gReturn As Long
Private m_bConnect As Boolean
Private gNotKeyForm As Boolean
Private Type sReturn
   Host As String
   Port As String
End Type

Private Type sReturnTimeOut
   TimeOut_Transaction  As String
   TimeOut_Search  As String
   TimeOut_Report  As String
End Type
Private Type USERREC
   UserID As String
   UserName As String
   AppID As String
   AppCode As String
   'Config Data
   HostList As String
End Type
Private Const CONST_HEADTIMEOUT = "HEADTIME"
Private Const CONST_HEAD_TRANSACTION = "T"
Private Const CONST_HEAD_SERACH = "S"
Private Const CONST_HEAD_REPORT = "R"
Private mRegisComplete As Boolean

Public Property Get REGIS_COMPLETE() As Boolean
   REGIS_COMPLETE = mRegisComplete
End Property

Private Sub cmdCancle_Click()
   mCancel = True
   Me.Hide
End Sub

Public Property Let gMacAddress(pData As String)
      mMacAddress = pData
End Property

Public Property Let gComputerName(pData As String)
      mComputerName = pData
End Property


Private Sub cmdCancle_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   On Error GoTo ErrHandle
   If Not gNotKeyForm Then
      cmdCancle.MousePointer = 99
   Else
      cmdCancle.MousePointer = 0
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancle_MouseMove")
   Err.Raise gErrhandler.LastErrNo, "cmdCancle_MouseMove", gErrhandler.LastErrMsg
End Sub

Private Function Check_DataRegister() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To txtRegister.count - 2
      If Trim$(txtRegister(i).Text) = "" Then
         MsgBox "กรุณากรอกข้อมูล " & lblItem(i).Caption, vbExclamation + vbOKOnly, gTitle
         mLock.UnlockUI
         txtRegister(i).SetFocus
         Exit Function
      End If
   Next i
   Check_DataRegister = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_DataRegister")
   Err.Raise gErrhandler.LastErrNo, "Check_DataRegister", gErrhandler.LastErrMsg
End Function

Private Sub cmdRegister_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String
   
   If Not Check_DataRegister Then
         GoTo BEFORE_EXIT
   End If
   sServiceName = "SEC_InsClientRegister"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMMON_VALUE", txtRegister(0).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAC_ADDRESS", txtRegister(1).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMPUTER_NAME", txtRegister(2).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", txtRegister(3).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtRegister(4).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_ADMIN", CN_ADMIN) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLIENT_REG_CODE", CLIENT_REG_CODE) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then
         GoTo BEFORE_EXIT
   End If
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   mRegisComplete = True
   MsgBox "การลงทะเบียนสำเร็จแล้ว สามารถเข้าสู่ระบบได้", vbInformation, MSG_TITLE_INFORMATION
   Unload Me
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRegister_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
    Dim ctl As control
   Dim i As Long
   If Not mDraw Then
      mDraw = True
      modSkin.LetForm = Me
      Call DrawTopBarAddHook
   End If
   
   txtRegister.Item(1).Text = mMacAddress
   txtRegister.Item(2).Text = mComputerName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Dim pCaption As String
   mDraw = False
   mForceChange = False
   Set mLock = New clsLockUI
   Call InitForm_Style(Me, True, True)
   mDC = Me.hdc
   Call CenterForm(Me)
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   gNotKeyForm = False
   mRegisComplete = False
   Me.Top = (Screen.Height - Me.Height) / 2
   Me.Left = (Screen.Width - Me.Width) / 2
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Close_App()
On Error GoTo ErrHandle
   If MsgBox("ต้องการออกจากโปรแกรมหรือไม่?", vbQuestion + vbYesNo, gTitle) = vbYes Then
      Unload Me
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Close_App")
   Err.Raise gErrhandler.LastErrNo, "Close_App", gErrhandler.LastErrMsg
End Sub



Private Sub DrawTopBarAddHook()
On Error GoTo ErrHandle
   Call DrawTopBar
   If gRuntime Then
      gPrevProc = SetWindowLong(Me.hwnd, GWL_WNDPROC, AddressOf TopBarWindowProc)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawTopBarAddHook")
   Err.Raise gErrhandler.LastErrNo, "DrawTopBarAddHook", gErrhandler.LastErrMsg
End Sub

Private Sub txtRegister_GotFocus(Index As Integer)
   On Error GoTo ErrHandle
   
   If Not gNotKeyForm Then
      Call HilightText(txtRegister(Index))
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegister_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRegister_GotFocus", gErrhandler.LastErrMsg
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
   pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call modSkin.DrawPicture(SkinDCT, pPicDC, 0, currentY, pWidth, pHeight)
   currentX = pWidth
   
   pW1 = pWidth
   pH1 = pHeight
   
   BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
   Do While currentX <= BodyWidth
      Set pBitmap = LoadResPicture("TM", vbResBitmap)
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCT, pPicDC, currentX, currentY, pWidth, pHeight)
      
      currentX = currentX + pWidth
   Loop
      
   Set pBitmap = LoadResPicture("TRC", vbResBitmap)
   pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call modSkin.DrawPicture(SkinDCT, pPicDC, BodyWidth, currentY, pWidth, pHeight)
   
   currentX = pWidth
   currentY = pHeight

   Do While currentY <= 27
      Set pBitmap = LoadResPicture("ML", vbResBitmap)
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCT, pPicDC, 0, currentY, pWidth, pHeight)
      currentX = pWidth
      pW1 = pWidth

      
      BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("MM", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDCT, pPicDC, currentX, currentY, pWidth, pHeight)
         currentX = currentX + pWidth
      Loop
      
      Set pBitmap = LoadResPicture("MR", vbResBitmap)
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCT, pPicDC, BodyWidth, currentY, pWidth, pHeight)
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
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCL, pPicDC, 0, currentY, pWidth, pHeight)
      
      Set pBitmap = LoadResPicture("MR", vbResBitmap)
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCR, pPicDC, 0, currentY, pWidth, pHeight)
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
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCB, pPicDC, 0, currentY, pWidth, pHeight)
      currentX = pWidth
      pW1 = pWidth

      
      BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
      Do While currentX <= BodyWidth
         Set pBitmap = LoadResPicture("MM", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDCB, pPicDC, currentX, currentY, pWidth, pHeight)
         currentX = currentX + pWidth
      Loop
      
      Set pBitmap = LoadResPicture("MR", vbResBitmap)
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCB, pPicDC, BodyWidth, currentY, pWidth, pHeight)
      currentX = pWidth

      currentY = currentY + pHeight
   Loop
   
   Set pBitmap = LoadResPicture("BLC", vbResBitmap)
   pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call modSkin.DrawPicture(SkinDCB, pPicDC, 0, BodyHeight, pWidth, pHeight)
   currentX = pWidth
   
   BodyWidth = (Me.Width / Screen.TwipsPerPixelX) - pW1
   Do While currentX <= BodyWidth
      Set pBitmap = LoadResPicture("BM", vbResBitmap)
      pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
      Call modSkin.DrawPicture(SkinDCB, pPicDC, currentX, BodyHeight, pWidth, pHeight)
      
      currentX = currentX + pWidth
   Loop
      
   Set pBitmap = LoadResPicture("BRC", vbResBitmap)
   pPicDC = modSkin.LoadPicture(mDC, pBitmap, pWidth, pHeight)
   Call modSkin.DrawPicture(SkinDCB, pPicDC, BodyWidth, BodyHeight, pWidth, pHeight)
   
   
   Call modSkin.DrawPicture(mDC, SkinDCT, 0, 0, Me.Width / Screen.TwipsPerPixelX, 27)
   Call modSkin.DrawPicture(mDC, SkinDCL, 0, 27, pWidth, (Me.Height / Screen.TwipsPerPixelY) - 54)
   Call modSkin.DrawPicture(mDC, SkinDCR, (Me.Width / Screen.TwipsPerPixelX) - pWidth, 27, pWidth, (Me.Height / Screen.TwipsPerPixelY) - 54)
   Call modSkin.DrawPicture(mDC, SkinDCB, 0, (Me.Height / Screen.TwipsPerPixelY) - 27, Me.Width / Screen.TwipsPerPixelX, 27)
   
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

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Call modSkin.RemoveForm
   If gRuntime Then
      Call SetWindowLong(Me.hwnd, GWL_WNDPROC, gPrevProc)
   End If
   Set frmChangePassword = Nothing
End Sub
