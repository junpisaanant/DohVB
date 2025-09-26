VERSION 5.00
Begin VB.Form frmEMSM204 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7245
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   7245
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   6255
      Index           =   0
      Left            =   0
      TabIndex        =   5
      Top             =   60
      Width           =   11715
      Begin VB.CommandButton cmdS_Rate 
         Caption         =   "สืบค้นอัตราค่าเช่าเครื่องจักรกลเอกชน"
         Height          =   495
         Left            =   3705
         TabIndex        =   0
         Top             =   1080
         Width           =   4125
      End
      Begin VB.CommandButton cmdS_Rate_ind 
         Caption         =   "สืบค้นอัตราค่าเช่าเครื่องจักรกลเอกชนครั้งหลังสุด"
         Height          =   495
         Left            =   3705
         TabIndex        =   1
         Top             =   1680
         Width           =   4125
      End
      Begin VB.CommandButton cmdS_Rent_Infor 
         Caption         =   "สืบค้นประวัติการขอเช่าเครื่องจักรกลเอกชนของหน่วยงาน"
         Height          =   495
         Left            =   3705
         TabIndex        =   2
         Top             =   2280
         Width           =   4125
      End
   End
   Begin VB.CommandButton cmdS_Exit 
      Caption         =   "กลับเมนูก่อนหน้า"
      Height          =   495
      Left            =   9900
      TabIndex        =   3
      Top             =   6600
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   60
      TabIndex        =   4
      Top             =   0
      Width           =   3975
   End
   Begin VB.Image imgBorderRight 
      Height          =   8745
      Left            =   11970
      Stretch         =   -1  'True
      Top             =   390
      Width           =   150
   End
End
Attribute VB_Name = "frmEMSM204"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSM204"
Private Const SCREEN_ID = "EMSM204"
Private Const TITLE_NAME = "เมนูการสืบค้น"
Private SCREEN_NO As String
Private Sub cmdS_Ec1_Click()
On Error GoTo ErrHandle
   Call Openform_Child(frmEMSS221, frmMain.hwnd, True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdS_Ec1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdS_Exit_Click()
   Unload Me
End Sub

Private Sub cmdS_Location_ower_Click()
   Call Openform_Child(frmEMSS217, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Location_Rent_Click()
   Call Openform_Child(frmEMSS218, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Move_Click()
   Call Openform_Child(frmEMSS215, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Rate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call Openform_Child(frmEMSS222, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdS_Rate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdS_Rate_ind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS223, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdS_Rate_ind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdS_Rent_Cancel_Click()
   Call Openform_Child(frmEMSS219, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Rent_Infor_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS224, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdS_Rent_Infor_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdS_Revenue_Click()
   Call Openform_Child(frmEMSS216, frmMain.hwnd, True)
End Sub

Private Sub cmdS_Status_Click()
   Call Openform_Child(frmEMSS220, frmMain.hwnd, True)
End Sub

Private Sub cmdSearch_Click()
   Call Openform_Child(frmEMSS213, frmMain.hwnd, True)
End Sub
Private Sub cmdS_Contract_Click()
   Call Openform_Child(frmEMSS214, frmMain.hwnd, True)
End Sub
Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   SCREEN_NO = "EMSM204"
   Me.tag = SCREEN_NO
   
   cmdS_Rate.tag = "EMSS222"
   cmdS_Rate_ind.tag = "EMSS223"
   cmdS_Rent_Infor.tag = "EMSS224"
   
   Call SetTagPermission(Me, SCREEN_NO, True)
   Call InitForm_Style(Me, True, True)
   fraMain(0).BackColor = &HE8EFE0
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSM204 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
