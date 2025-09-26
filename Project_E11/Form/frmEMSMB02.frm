VERSION 5.00
Begin VB.Form frmEMSMB02 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7275
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "สืบค้น"
      Height          =   7035
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นบันทึกงานซ่อมหรือส่วนบริการเอกชน (พ.4-09)"
         Height          =   615
         Index           =   0
         Left            =   3968
         TabIndex        =   13
         Top             =   1410
         Width           =   3945
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นสรุปใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"
         Height          =   615
         Index           =   4
         Left            =   3968
         TabIndex        =   9
         Top             =   3480
         Width           =   3945
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นข้อมูลการตรวจรับพัสดุ (พ.1-28/1)"
         Height          =   615
         Index           =   6
         Left            =   3968
         TabIndex        =   11
         Top             =   4860
         Width           =   3945
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นราคาซื้อครั้งหลังสุด"
         Height          =   615
         Index           =   5
         Left            =   3968
         TabIndex        =   10
         Top             =   4170
         Width           =   3945
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นข้อมูลสัญญาการจัดซื้อเครื่องจักรกล"
         Height          =   615
         Index           =   3
         Left            =   3968
         TabIndex        =   8
         Top             =   2805
         Width           =   3945
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืบค้นข้อมูลใบจัดซื้อ / จ้าง (พ.1-01)"
         Height          =   615
         Index           =   2
         Left            =   3968
         TabIndex        =   7
         Top             =   2115
         Width           =   3945
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "สืนค้นข้อมูลใบเบิกของ (พ.20)"
         Height          =   615
         Index           =   1
         Left            =   3968
         TabIndex        =   6
         Top             =   1410
         Width           =   3945
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   480
         Left            =   9810
         TabIndex        =   12
         Top             =   6435
         Width           =   1755
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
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
Attribute VB_Name = "frmEMSMB02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSMB02"
Private Const FORM_TITLE = "เมนูการสืบค้น"
Private Const SCREEN_ID = "EMSMB02"
Private mSCREEN_NO As String
Private partTypeDesc As String
Private Const CMD_B19_TITLE = "สืบค้นข้อมูลสัญญาการจัดซื้อ"

Private WithEvents frmB17 As frmEMSSB17
Attribute frmB17.VB_VarHelpID = -1
Private WithEvents frmB18 As frmEMSSB18
Attribute frmB18.VB_VarHelpID = -1
Private WithEvents frmB19 As frmEMSSB19
Attribute frmB19.VB_VarHelpID = -1
Private WithEvents frmB20 As frmEMSSB20
Attribute frmB20.VB_VarHelpID = -1
Private WithEvents frmB21 As frmEMSSB21
Attribute frmB21.VB_VarHelpID = -1
Private WithEvents frmB27 As frmEMSSB27
Attribute frmB27.VB_VarHelpID = -1
Private WithEvents frmB31 As frmEMSSB31
Attribute frmB31.VB_VarHelpID = -1
Private WithEvents frmB32 As frmEMSSB32
Attribute frmB32.VB_VarHelpID = -1

Private Sub cmdExit_Click()
   Call Me.Hide
   Call Unload(Me)
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE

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

   Frame1.BackColor = COLOR_TAB_PANEL

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   cmdSearch(3).Caption = CMD_B19_TITLE & partTypeDesc
   
   Call SetTagButton
   Call InitForm_Style(Me, True, True)
   Call SetTabIndex
   Select Case gCurrAppPartType
      Case "S"
         cmdSearch(0).Visible = True
         cmdSearch(1).Visible = False
         cmdSearch(2).Caption = "สืบค้นข้อมูลใบจัดจ้าง (พ.1-01)"
         cmdSearch(3).Caption = "สืบค้นข้อมูลสัญญาจ้าง"
         cmdSearch(4).Caption = "สืบค้นสรุปใบสั่งจ้าง (พ.1-28)"
         cmdSearch(5).Caption = "สืบค้นราคาจ้างครั้งหลังสุด"
      Case Else
         cmdSearch(0).Visible = False
         cmdSearch(1).Visible = True
   End Select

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
   RaiseEvent UnloadForm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
      Select Case Index
         Case 0
            Set frmB31 = New frmEMSSB31
            Call Openform_Child(frmB31, frmMain.hwnd, True)
         Case 1
            Set frmB17 = New frmEMSSB17
            Call Openform_Child(frmB17, frmMain.hwnd, True)
         Case 2
            Select Case gCurrAppPartType
               Case gAppType.App_Part_Type_S
                  Set frmB32 = New frmEMSSB32
                  Call Openform_Child(frmB32, frmMain.hwnd, True)
               Case Else
                  Set frmB18 = New frmEMSSB18
                  Call Openform_Child(frmB18, frmMain.hwnd, True)
            End Select
         Case 3
            Set frmB19 = New frmEMSSB19
            Call Openform_Child(frmB19, frmMain.hwnd, True)
         Case 4
            Set frmB27 = New frmEMSSB27
            Call Openform_Child(frmB27, frmMain.hwnd, True)
         Case 5
            Set frmB20 = New frmEMSSB20
            Call Openform_Child(frmB20, frmMain.hwnd, True)
         Case 6
            Set frmB21 = New frmEMSSB21
            Call Openform_Child(frmB21, frmMain.hwnd, True)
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

Private Sub SetTagButton()
On Error GoTo ErrHandle
   
   Dim partType As String
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      partType = "EMSSB"
      partTypeDesc = "เครื่องจักรกล"
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      partType = "EMSSC"
      partTypeDesc = "ครุภัณฑ์สำนักงาน"
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_S Then
      partType = "EMSSE"
      partTypeDesc = "จัดจ้าง"
   End If
     
   cmdSearch(0).tag = partType & "31"
   cmdSearch(1).tag = partType & "17"
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      cmdSearch(2).tag = partType & "32"
   Else
      cmdSearch(2).tag = partType & "18"
   End If
   cmdSearch(3).tag = partType & "19"
   cmdSearch(4).tag = partType & "27"
   cmdSearch(5).tag = partType & "20"
   cmdSearch(6).tag = partType & "21"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTagButton")
   Err.Raise gErrhandler.LastErrNo, "SetTagButton", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   Dim i As Integer
   Index = 0

   For i = 0 To cmdSearch.count - 1
        cmdSearch(i).tabIndex = Index
        Index = Index + 1
   Next i
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub frmB17_UnloadForm()
   Set frmB17 = Nothing
   Call Me.Show
End Sub

Private Sub frmB18_UnloadForm()
   Set frmB18 = Nothing
   Call Me.Show
End Sub

Private Sub frmB19_UnloadForm()
   Set frmB19 = Nothing
   Call Me.Show
End Sub

Private Sub frmB20_UnloadForm()
   Set frmB20 = Nothing
   Call Me.Show
End Sub

Private Sub frmB21_UnloadForm()
   Set frmB21 = Nothing
   Call Me.Show
End Sub

Private Sub frmB27_UnloadForm()
   Set frmB27 = Nothing
   Call Me.Show
End Sub

Private Sub frmB31_UnloadForm()
   Set frmB31 = Nothing
   Call Me.Show
End Sub

Private Sub frmB32_UnloadForm()
   Set frmB32 = Nothing
   Call Me.Show
End Sub
