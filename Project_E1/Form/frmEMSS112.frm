VERSION 5.00
Begin VB.Form frmEMSS112 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   -2085
   ClientTop       =   3255
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10260
      TabIndex        =   30
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   29
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1440
      TabIndex        =   12
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2820
      TabIndex        =   13
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8820
      TabIndex        =   15
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4200
      TabIndex        =   14
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   60
      TabIndex        =   16
      Top             =   -60
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   2535
         Left            =   945
         TabIndex        =   22
         Top             =   600
         Width           =   9510
         Begin VB.CommandButton cmdid 
            Caption         =   "..."
            Height          =   300
            Left            =   2220
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   840
            Width           =   315
         End
         Begin VB.CommandButton cmdEng_id 
            Caption         =   "..."
            Height          =   300
            Left            =   2220
            Style           =   1  'Graphical
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   480
            Width           =   315
         End
         Begin VB.CheckBox chkActive 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   285
            Left            =   1635
            TabIndex        =   6
            Top             =   1920
            Width           =   885
         End
         Begin EMS.SmartTextBox txt_id 
            Height          =   315
            Left            =   1620
            TabIndex        =   0
            Top             =   480
            Width           =   555
            _extentx        =   979
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            inputstyle      =   1
            maxlength       =   2
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":0000
            textfont        =   "frmEMSS112.frx":002C
         End
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1620
            TabIndex        =   2
            Top             =   840
            Width           =   555
            _extentx        =   979
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            inputstyle      =   1
            maxlength       =   1
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":0058
            textfont        =   "frmEMSS112.frx":0084
         End
         Begin EMS.SmartTextBox txtCode_name 
            Height          =   315
            Left            =   1635
            TabIndex        =   4
            Top             =   1200
            Width           =   7275
            _extentx        =   12832
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   50
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":00B0
            textfont        =   "frmEMSS112.frx":00DC
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1635
            TabIndex        =   5
            Top             =   1560
            Width           =   7275
            _extentx        =   12832
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   250
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":0108
            textfont        =   "frmEMSS112.frx":0134
         End
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   2610
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   480
            Width           =   6255
            _extentx        =   11033
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   50
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":0160
            textfont        =   "frmEMSS112.frx":018C
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   795
            TabIndex        =   28
            Top             =   1545
            Width           =   735
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อสมรรถนะ"
            ForeColor       =   &H00FF0000&
            Height          =   300
            Left            =   30
            TabIndex        =   27
            Top             =   1200
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสสมรรถนะ"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   30
            TabIndex        =   26
            Top             =   840
            Width           =   1500
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   30
            TabIndex        =   25
            Top             =   480
            Width           =   1500
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   795
            TabIndex        =   23
            Top             =   1920
            Width           =   735
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   180
         TabIndex        =   17
         Top             =   6120
         Width           =   11415
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   32
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":01B8
            textfont        =   "frmEMSS112.frx":01E4
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _extentx        =   3625
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":0210
            textfont        =   "frmEMSS112.frx":023C
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   32
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":0268
            textfont        =   "frmEMSS112.frx":0294
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _extentx        =   3625
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            fixlength       =   0
            textfont        =   "frmEMSS112.frx":02C0
            textfont        =   "frmEMSS112.frx":02EC
            alignment       =   2
            alignment       =   2
         End
         Begin VB.Label Label28 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   21
            Top             =   180
            Width           =   555
         End
         Begin VB.Label Label27 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   20
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label26 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   19
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   18
            Top             =   180
            Width           =   735
         End
      End
   End
End
Attribute VB_Name = "frmEMSS112"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS112"
Private Const SCREEN_ID = "EMSS112"
Private Const TITLE_NAME = "ข้อมูลรหัสสมรรถนะ"
Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private iMode As Enum_ScrMode
Private Data As Boolean
Private Old_id As String
Private TypeID As String
Private CodeID As String

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData_Enter Then
      GoTo BEFORE_EXIT:
   End If
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   If DeleteData Then
      iMode = Initial
      txt_id.Text = ""
      txtName.Text = ""
      Call ClearAllData
      mLock.UnlockUI
      txt_id.SetFocus
   Else
      iMode = Ready
   End If
   Screen.MousePointer = vbDefault
   Call SetButton(iMode)
   Call SetMode(Me, iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
Dim errcode As Long
Dim Frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Screen.MousePointer = vbHourglass
   Set Frm = New frmEMSS129
   Load Frm
   If Not Frm.LoadFormCancel Then
      Frm.Show vbModal
      If Not Frm.SelectCancel Then
         If iMode <> Add Then
            Call ClearAllData
         End If
         txt_id.Text = Frm.gId
         txtName.Text = Frm.gDesc
      End If
      Old_id = txt_id.Text
      Unload Frm
   Else
      Unload Frm
   End If
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdid_Click()
On Error GoTo ErrHandle
Dim errcode As Long
Dim sData As String
Dim Frm As frmEMSS131
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not ValidateData_id Then
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   Else
      Screen.MousePointer = vbHourglass
      Set Frm = New frmEMSS131
      Frm.EQ_TYPE_CODE = Trim$(txt_id.Text)
      Load Frm
      If Not Frm.LoadFormCancel Then
         Frm.Show vbModal
         If Not Frm.SelectCancel Then
            If Trim$(txt_id.Text) = "" Then
               txt_id.Text = Frm.EQ_TYPE_CODE
            End If
            txtCode.Text = Frm.EQ_CAP_CODE
            If Not LoadData And LoadData_id Then
               txtCode.Text = ""
               Call ClearAllData
               mLock.UnlockUI
               txtCode.SetFocus
               GoTo BEFORE_EXIT
            End If
            Call SaveOld
            Data = True
            iMode = Ready
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
         End If
      End If
      Unload Frm
      Screen.MousePointer = vbDefault
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS112 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Screen.MousePointer = vbHourglass
   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If InsertData Then
         Call CheckBeforeLoadData
      End If
   ElseIf iMode = Edit Then
      If UpdateData Then
         Call CheckBeforeLoadData
      Else
      End If
   End If
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS131
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData_id Then
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   Else
      Screen.MousePointer = vbHourglass
      Set Frm = New frmEMSS131
      Frm.EQ_TYPE_CODE = Trim$(txt_id.Text)
      Load Frm
      If Not Frm.LoadFormCancel Then
         Frm.Show vbModal
         If Not Frm.SelectCancel Then
            txt_id.Text = Frm.EQ_TYPE_CODE
            txtCode.Text = Frm.EQ_CAP_CODE
            If Not LoadData Then
               txtCode.Text = ""
               Call ClearAllData
               mLock.UnlockUI
               txtCode.SetFocus
               GoTo BEFORE_EXIT
            End If
            Call SaveOld
            Data = True
            iMode = Ready
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
         End If
      End If
      Unload Frm
      Screen.MousePointer = vbDefault
   End If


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
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdid.tag = "SEARCH"
   cmdEng_id.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True, True)
   iMode = Initial
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearField
   iMode = Add
   cmdEng_id.enabled = True
   cmdid.enabled = False
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   chkActive.value = 1
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      Call ClearField
      iMode = Initial
      chkActive.value = 0
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      mLock.UnlockUI
      txt_id.SetFocus
   Else
      Call CheckBeforeLoadData(False)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub CheckBeforeLoadData(Optional bNonShowMsg As Boolean = True)
On Error GoTo ErrHandle

   If Len(Trim$(txt_id.Text)) = 2 Then
      If Not LoadData(bNonShowMsg) Then
         txt_id.Text = ""
         txtCode.Text = ""
         Call ClearField
         mLock.UnlockUI
         txtCode.SetFocus
         iMode = Initial
      Else
         iMode = Ready
      End If
   Else
      txt_id.Text = ""
      txtCode.Text = ""
      Call ClearField
      mLock.UnlockUI
      txtCode.SetFocus
      iMode = Initial
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckBeforeLoadData")
   Err.Raise gErrhandler.LastErrNo, "CheckBeforeLoadData", gErrhandler.LastErrMsg
End Sub
Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Edit
   cmdEng_id.enabled = False
   cmdid.enabled = False
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub
Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub
Private Sub txt_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      txtName.Text = ""
'      Call ClearAllData
'      chkActive.Value = 1
   Else
      
      iMode = Initial
      Call ClearAllData
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      txtName.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txt_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txt_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txt_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txt_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txt_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Old_id = Trim$(txt_id.Text)
   
   
   If KeyCode = 13 Then
      If Trim$(txt_id.Text) <> "" Then
         If Not ValidateData_id Then
            GoTo BEFORE_EXIT
         Else
            If Not LoadData_id Then
               mLock.UnlockUI
               txt_id.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txt_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Edit Then
      txtCode_name.Text = ""
      txtRemark.Text = ""
      chkActive.value = 1
      txtCreateUser.Text = ""
      txtCreateDate.Text = ""
      txtUpdateUser.Text = ""
      txtUpdateDate.Text = ""
   ElseIf iMode <> Add Then
      txtCode_name.Text = ""
      txtRemark.Text = ""
      chkActive.value = 0
      txtCreateUser.Text = ""
      txtCreateDate.Text = ""
      txtUpdateUser.Text = ""
      txtUpdateDate.Text = ""
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtCode_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim temp As String
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

  If iMode <> Add Then
      If KeyCode = 13 Then
         If Trim$(txtCode.Text) <> "" Then
            If Not ValidateData_Enter Then
               Data = False
               iMode = Initial
               Call SetMode(Me, iMode)
               Call SetButton(iMode)
               Call ClearAllData2
               GoTo BEFORE_EXIT
            ElseIf iMode <> Add Then
               If Not CheckKeyDown_Permission(cmdid.tag, KeyCode) Then GoTo BEFORE_EXIT
               If Not LoadData Then
                  temp = txtCode.Text
                  Data = False
                  iMode = Initial
                  Call SetMode(Me, iMode)
                  Call SetButton(iMode)
                  Call ClearAllData2
                  txtCode.Text = temp
                  mLock.UnlockUI
                  txtCode.SetFocus
                  GoTo BEFORE_EXIT
               Else
                  Call SaveOld
                  Data = True
                  iMode = Ready
                  Call SetMode(Me, iMode)
                  Call SetButton(iMode)
               End If
            End If
         End If
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearAllData()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      
       If (TypeOf obj Is SmartTextBox) Then
         If obj.Name <> "txt_id" Then
            obj.Text = ""
         End If
       End If
       If (TypeOf obj Is CheckBox) Then
           obj.value = False
       End If
   Next obj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub
Private Sub ClearAllData2()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      
       If (TypeOf obj Is SmartTextBox) Then
         If obj.Name = txt_id.Name Or obj.Name = txtName.Name Then
         Else
            obj.Text = ""
         End If
       End If
       If (TypeOf obj Is CheckBox) Then
           obj.value = False
       End If
   Next obj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData2")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData2", gErrhandler.LastErrMsg
End Sub
Private Function LoadData(Optional bNonShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sCode As String

   LoadData = False

   sID = Trim$(txt_id.Text)
   sCode = Trim$(txtCode.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   txtCode_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   sChek = gSaSc.SASDGetValue(rcode, "STATUS")
   If sChek = gSTATUS_OK Then
      chkActive.value = 1
   Else
      chkActive.value = 0
   End If
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
      
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
         Next obj
         cmdEng_id.enabled = cBoolTag(cmdEng_id.tag) 'True
         cmdid.enabled = cBoolTag(cmdid.tag)
         txtCode.Locked = False
         txt_id.Locked = False
         txtCode_name.Locked = True
         txtRemark.Locked = True

      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
         Next obj
         cmdEng_id.enabled = True
         cmdid.enabled = False
         If txt_id.enabled And txt_id.Visible Then
            mLock.UnlockUI
            txt_id.SetFocus
         End If

      Case Edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = True
            End If
         Next obj
         cmdEng_id.enabled = False
         cmdid.enabled = False
         txt_id.enabled = False
         txtCode.enabled = False
'         txtCode.Locked = True
'         txt_id.Locked = True
         If txtCode_name.enabled And txtCode_name.Visible Then
            mLock.UnlockUI
            txtCode_name.SetFocus
         End If
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.enabled = False
            End If
         Next obj
         cmdEng_id.enabled = cBoolTag(cmdEng_id.tag) 'True
'         cmdid.Enabled = cBoolTag(cmdid.Tag)
         txt_id.Locked = False
         txtCode.Locked = False
         txtCode_name.Locked = True
         txtRemark.Locked = True
   End Select
   
   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData_Enter() As Boolean
On Error GoTo ErrHandle

   ValidateData_Enter = False
   If Trim$(txt_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt_id.Text) Or Len(Trim$(txt_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtCode.Text) Or Len(Trim$(txtCode.Text)) < 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCode.SetFocus
      GoTo BEFORE_EXIT:
   End If
   
   ValidateData_Enter = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Enter")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Enter", gErrhandler.LastErrMsg
End Function
Private Sub SaveOld()
On Error GoTo ErrHandle

   TypeID = Trim$(txt_id.Text)
   CodeID = Trim$(txtCode.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is CheckBox) Then
           obj.value = False
       End If
   Next obj
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub StoreOld()
On Error GoTo ErrHandle

   If TypeID <> "" And CodeID <> "" Then
      txt_id.Text = TypeID
      txtCode.Text = CodeID
      If Not LoadData_id Then
         txt_id.Text = ""
         Call ClearAllData
         mLock.UnlockUI
         Data = False
         txt_id.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not LoadData Then
         txtCode.Text = ""
         Call ClearAllData
         mLock.UnlockUI
         Data = False
         txtCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StoreOld")
   Err.Raise gErrhandler.LastErrNo, "StoreOld", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   Select Case Len(Trim$(txt_id.Text))
   Case Is = 0
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   End Select
   
   If Len(Trim$(txt_id.Text)) < 2 Or Not IsNumeric(txt_id.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   Select Case Len(Trim$(txtCode.Text))
      Case Is = 0
         Call GetResMsg(0, GetMsg(Missing_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtCode.SetFocus
         GoTo BEFORE_EXIT
   End Select
   If Len(Trim$(txtCode.Text)) < 1 Or Not IsNumeric(txtCode.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtCode_name.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCode_name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sID As String
Dim sCode As String
Dim sName As String
Dim sRemark As String
Dim sCheck As String
Dim sData As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

InsertData = False

   sID = Trim$(txt_id.Text)
   sCode = Trim$(txtCode.Text)
   sName = Trim$(txtCode_name.Text)
   sRemark = Trim$(txtRemark.Text)

   If chkActive.value = 1 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sCheck) Then GoTo BEFORE_EXIT
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_InsEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E1_InsEquipCap" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_InsEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_CAP_CODE") > 0 Then
         txtCode.SetFocus
      End If
      If InStr(pMsg, "EQ_CAP_NAME") > 0 Then
         txtCode_name.SetFocus
      End If
   End If
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Add_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sID As String
Dim sCode As String
Dim sName As String
Dim sRemark As String
Dim sCheck As String
Dim sData As String
Dim pMsgDetail  As String
Dim pMsg As String
Dim pCode As String

UpdateData = False

   sID = Trim$(txt_id.Text)
   sCode = Trim$(txtCode.Text)
   sName = Trim$(txtCode_name.Text)
   sRemark = Trim$(txtRemark.Text)

   If chkActive.value = 1 Then
      sCheck = gSTATUS_OK
   Else
      sCheck = gSTATUS_CANCEL
   End If

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sCheck) Then GoTo BEFORE_EXIT
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_UpdEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_EDIT_FAIL, , "E1_UpdEquipCap" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_UpdEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "EQ_CAP_CODE") > 0 Then
         txtCode.SetFocus
      End If
      If InStr(pMsg, "EQ_CAP_NAME") > 0 Then
         txtCode_name.SetFocus
      End If
   End If
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sID As String
Dim sCode As String

DeleteData = False

   sID = Trim$(txt_id.Text)
   sCode = Trim$(txtCode.Text)

   pSASD = gSaSc.SASDAlloc
   
   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_DelEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E1_DelEquipCap" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_DelEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_id() As Boolean
On Error GoTo ErrHandle

   ValidateData_id = False
   
   If Trim$(txt_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label41.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt_id.Text) Or Len(Trim$(txt_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label41.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   ValidateData_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function LoadData_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadData_id = False
   
   sID = Trim$(txt_id.Text)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label41.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   txtName.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")

   LoadData_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_id")
   Err.Raise gErrhandler.LastErrNo, "LoadData_id", gErrhandler.LastErrMsg
End Function

Private Sub txtCode_name_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCode_name)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_name_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtCode_name_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRemark)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRemark_GotFocus", gErrhandler.LastErrMsg
End Sub
