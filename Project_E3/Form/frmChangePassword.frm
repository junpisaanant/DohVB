VERSION 5.00
Begin VB.Form frmChangePassword 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Change Password"
   ClientHeight    =   4650
   ClientLeft      =   3420
   ClientTop       =   2610
   ClientWidth     =   7365
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4650
   ScaleWidth      =   7365
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00800000&
      Height          =   3735
      Left            =   60
      TabIndex        =   0
      Top             =   420
      Visible         =   0   'False
      Width           =   7215
      Begin EMS.SmartTextBox txtUserName 
         Height          =   315
         Left            =   1830
         TabIndex        =   8
         Top             =   1080
         Width           =   4575
         _extentx        =   8070
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmChangePassword.frx":0000
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   3870
         TabIndex        =   7
         Top             =   2850
         Width           =   1485
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "ตกลง"
         Height          =   375
         Left            =   2220
         TabIndex        =   6
         Top             =   2850
         Width           =   1485
      End
      Begin EMS.SmartTextBox txtOldPassword 
         Height          =   315
         Left            =   1830
         TabIndex        =   9
         Top             =   1440
         Width           =   4575
         _extentx        =   8070
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         passwordchar    =   "*"
         maxvalue        =   0
         maxlength       =   50
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmChangePassword.frx":002C
      End
      Begin EMS.SmartTextBox txtNewPassword 
         Height          =   315
         Left            =   1830
         TabIndex        =   10
         Top             =   1800
         Width           =   4575
         _extentx        =   8070
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         passwordchar    =   "*"
         maxvalue        =   0
         maxlength       =   50
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmChangePassword.frx":0058
      End
      Begin EMS.SmartTextBox txtConfirmPassword 
         Height          =   315
         Left            =   1830
         TabIndex        =   11
         Top             =   2160
         Width           =   4575
         _extentx        =   8070
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         passwordchar    =   "*"
         maxvalue        =   0
         maxlength       =   50
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmChangePassword.frx":0084
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยืนยันรหัสผ่านใหม่"
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   270
         TabIndex        =   5
         Top             =   2250
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผ่านใหม่"
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   270
         TabIndex        =   4
         Top             =   1890
         Width           =   1455
      End
      Begin VB.Label lblHeader 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เปลี่ยนรหัสผ่าน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   14.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   360
         Left            =   2670
         TabIndex        =   3
         Top             =   450
         Width           =   1650
      End
      Begin VB.Label lblUserName 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้ใช้"
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   270
         TabIndex        =   2
         Top             =   1140
         Width           =   1455
      End
      Begin VB.Label lblOldPassword 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผ่านเดิม"
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   270
         TabIndex        =   1
         Top             =   1530
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmChangePassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private Const MODULE_NAME = "frmChangePassword"
Private mDC As Long
Private mCaption As String
Private mCancel As Boolean
Private mDraw As Boolean
Private mLock As clsLockUI
Private mForceChange As Boolean

Private Sub cmdCancel_Click()
   mCancel = True
   Me.Hide
End Sub

Private Function ChangePwdUser() As Boolean
On Error GoTo ErrHandle
   Dim pSASDIN As Long
   Dim pSASDOUT As Long
   Dim pRetCode As Long
   Dim pRetMsg As String
   Dim pErrMsg As String
   ChangePwdUser = False
         
   pSASDIN = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASDIN) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASDIN, "USER_ID", gUser.UserID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "OLD_PASSWORD", txtOldPassword.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASDIN, "NEW_PASSWORD", txtNewPassword.Text) Then GoTo BEFORE_EXIT
            
   If Not CallService(gSASc, "SEC_ChangePwdUser", pSASDIN, pSASDOUT) Then
      GoTo BEFORE_EXIT
   End If
   'If Not SASDShow_Return_List(gSASc, pSASDOUT) Then
   '   GoTo BEFORE_EXIT
   'End If
   pRetCode = val(SASDGetValue(gSASc, pSASDOUT, "RET_CODE"))
   pRetMsg = SASDGetValue(gSASc, pSASDOUT, "RET_MSG")
   
      '----------- Diff Code For SEC Only -------------
         '2000=Invalid username or password
         '2001=User not login
         '2002=Invalid user
         '2003=Invalid old password
         '2004=New password is equal to old password
      '------------------------------------------------
      
   If pRetCode <> 0 Then
      If pRetCode = 1001 Then
         pErrMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
         Call GetResMsg(0, GetMsg(Invalid_UserOrPassWord), pErrMsg, vbCritical, MSG_TITLE_CRITICAL)
      'ElseIf pRetCode >= RET_INVALID_NOT_NULL Then
      '   pErrMsg = gSASc.SASDGetValue(pSASDOUT, "RET_MSG")
      '   Call GetResMsg(ERR_CODE_LOGIN_FAIL, , pErrMsg, vbCritical, MSG_TITLE_CRITICAL)
      ElseIf pRetCode = 2000 Then
         gDetail = pRetMsg
         MsgBox GetMsg(Invalid_UserOrPassWord), vbExclamation, MSG_TITLE_EXCLAMATION
      ElseIf pRetCode = 2003 Then
         gDetail = pRetMsg
         MsgBox GetMsg(Invalid_OldPassWord), vbExclamation, MSG_TITLE_EXCLAMATION
      ElseIf pRetCode = 2004 Then
         gDetail = pRetMsg
         MsgBox GetMsg(Invalid_Equal_PassWord), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         gDetail = "Err Code = " & CStr(pRetCode) & vbCrLf & _
                   "Err Msg= " & pRetMsg
         MsgBox "ไม่สามารถเปลี่ยนรหัสผ่านได้", vbExclamation, MSG_TITLE_EXCLAMATION
      End If
      GoTo BEFORE_EXIT
   End If
   ChangePwdUser = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangePwdUser")
   err.Raise gErrhandler.LastErrNo, "ChangePwdUser", gErrhandler.LastErrMsg
End Function

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Len(txtOldPassword.Text) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, "รหัสผ่านเดิม"))
      txtOldPassword.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtNewPassword.Text) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, "รหัสผ่านใหม่"))
      txtOldPassword.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtConfirmPassword.Text) = 0 Then
      Call MsgBox(GetMsg(Missing_Data, "ยืนยันรหัสผ่านใหม่"))
      txtOldPassword.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtNewPassword.Text <> txtConfirmPassword.Text Then
      Call MsgBox("ยืนยันรหัสผ่านไม่ถูกต้อง กรุณาระบุใหม่", vbExclamation)
      txtNewPassword.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ChangePwdUser Then
      GoTo BEFORE_EXIT
   End If
   MsgBox ("การเปลี่ยนรหัสผ่านเสร็จสิ้น")
   Unload Me
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   Dim ctl As control
   Dim i As Long
   If Not mDraw Then
      mDraw = True
      modSkin.LetForm = Me
      Call DrawTopBarAddHook
   End If
   Frame1.Visible = True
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
   err.Raise gErrhandler.LastErrNo, "DrawTopBar", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "DrawTopBarAddHook", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   Dim pCaption As String
   mDraw = False
   mForceChange = False
   Set mLock = New clsLockUI
   mDC = Me.hdc
   txtUserName.Text = gUser.UserName
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Call modSkin.RemoveForm
   If gRuntime Then
      Call SetWindowLong(Me.hwnd, GWL_WNDPROC, gPrevProc)
   End If
   Set frmChangePassword = Nothing
End Sub

