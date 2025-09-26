VERSION 5.00
Begin VB.Form frmEMSMA02 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11865
   LinkTopic       =   "Form3"
   ScaleHeight     =   7275
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7035
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdSearch 
         Caption         =   "  สืบค้นการตรวจสอบและติดตามราคา  วัสดุสำนักงาน"
         Height          =   615
         Index           =   3
         Left            =   3378
         TabIndex        =   10
         Top             =   3720
         Width           =   4905
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นการตรวจสอบและติดตามสถานะ การจัดซื้อวัสดุสำนักงาน"
         Height          =   615
         Index           =   2
         Left            =   3371
         TabIndex        =   9
         Top             =   3000
         Width           =   4905
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นยอดคงเหลือของวัสดุสำนักงาน"
         Height          =   615
         Index           =   1
         Left            =   3371
         TabIndex        =   8
         Top             =   2280
         Width           =   4905
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นสรุปการจัดซื้อวัสดุสำนักงาน"
         Height          =   615
         Index           =   0
         Left            =   3371
         TabIndex        =   7
         Top             =   1560
         Width           =   4905
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   480
         Left            =   10080
         TabIndex        =   6
         Top             =   6435
         Width           =   1485
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   0
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   4
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   3
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   2
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   1
         Top             =   0
         Width           =   1000
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSMA02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSMA02"
Private Const TITLE_NAME = "เมนูการสืบค้น"
Private Const SCREEN_ID = "EMSMA02"

Public Event UnloadForm()

Private WithEvents frmSA61 As frmEMSSA61
Attribute frmSA61.VB_VarHelpID = -1
Private WithEvents frmSA62 As frmEMSSA62
Attribute frmSA62.VB_VarHelpID = -1
Private WithEvents frmSA63 As frmEMSSA63
Attribute frmSA63.VB_VarHelpID = -1
Private WithEvents frmSA64 As frmEMSSA64
Attribute frmSA64.VB_VarHelpID = -1

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Me.Hide
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function Login() As Boolean
On Error GoTo ErrHandle
   
   Login = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Login")
   Err.Raise gErrhandler.LastErrNo, "Login", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer, j As Integer

   Frame1.BackColor = COLOR_TAB_PANEL

   For i = cmdSearch.LBound To cmdSearch.UBound
      Call SetCtrlProperty(cmdSearch(i), j)
   Next i
   
   Call SetCtrlProperty(cmdExit, j)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case index
      Case 0
         Set frmSA61 = New frmEMSSA61
         Call Openform_Child(frmSA61, frmMain.hwnd, True)
      Case 1
         Set frmSA62 = New frmEMSSA62
         Call Openform_Child(frmSA62, frmMain.hwnd, True)
      Case 2
         Set frmSA63 = New frmEMSSA63
         Call Openform_Child(frmSA63, frmMain.hwnd, True)
      Case 3
         Set frmSA64 = New frmEMSSA64
         Call Openform_Child(frmSA64, frmMain.hwnd, True)
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
      
   cmdSearch(0).tag = "EMSSA61"
   cmdSearch(1).tag = "EMSSA62"
   cmdSearch(2).tag = "EMSSA63"
   cmdSearch(3).tag = "EMSSA64"
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty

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
   Set frmEMSMA02 = Nothing
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmSA61_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmSA61 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmSA61_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmSA62_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmSA62 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmSA62_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmSA63_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set frmSA63 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmSA63_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmSA64_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmSA64 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmSA64_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
