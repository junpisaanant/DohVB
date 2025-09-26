VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Begin VB.Form frmACCS103 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11910
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   11910
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   14
      Top             =   6705
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   13
      Top             =   -90
      Width           =   11715
      Begin EMS.SmartTextBox txtRemark 
         Height          =   555
         Left            =   2730
         TabIndex        =   8
         Top             =   3840
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.CommandButton cmdCalen 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3930
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   2400
         Width           =   375
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   17
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblCreatUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   25
            Top             =   60
            Width           =   555
         End
         Begin VB.Label lblCreatDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   24
            Top             =   60
            Width           =   855
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   23
            Top             =   60
            Width           =   915
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   22
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Left            =   3480
         TabIndex        =   1
         Top             =   1455
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   2730
         TabIndex        =   4
         Top             =   2400
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtAmt 
         Height          =   315
         Left            =   2730
         TabIndex        =   7
         Top             =   3360
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   2730
         TabIndex        =   6
         Top             =   2880
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3900
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   1455
         Width           =   4650
         _ExtentX        =   8202
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   2730
         TabIndex        =   0
         Top             =   1455
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF101 
         Height          =   315
         Left            =   2730
         TabIndex        =   3
         Top             =   1920
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1965
         TabIndex        =   31
         Top             =   3840
         Width           =   675
      End
      Begin VB.Label lblReq 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1800
         TabIndex        =   30
         Top             =   2940
         Width           =   840
      End
      Begin VB.Label lblAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1875
         TabIndex        =   29
         Top             =   3420
         Width           =   765
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2325
         TabIndex        =   28
         Top             =   2445
         Width           =   315
      End
      Begin VB.Label lblP101 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-01"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1785
         TabIndex        =   27
         Top             =   1965
         Width           =   855
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1950
         TabIndex        =   26
         Top             =   1440
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1360
      TabIndex        =   10
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4110
      TabIndex        =   12
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2740
      TabIndex        =   11
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   15
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   16
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS103"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS103"
Private Const SCREEN_ID = gA1_FORM_F101_CODE
Private Const TITLE_NAME = "บันทึก พ.1-01"

Private mClsOrg As clsOrg

Private m_Org_ID As String
Private m_F101_NO As String

Private smode As Enum_ScrMode

Private s_F101_ID As String
Private s_Org_Code As String
Private s_ORG_NAME As String
Private s_F101_NO As String
Private s_F101_DATE As String
Private s_REQUEST_NO As String
Private s_TOTAL_AMT As String
Private s_REMARK As String
Private s_DOC_STATUS As String
Private s_CREATE_USER As String
Private s_CREATE_DATETIME As String
Private s_UPDATE_USER As String
Private s_UPDATE_DATETIME As String

Private mBlnFromReserve As Boolean
Private m_Cancel As Boolean
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mFrmReserve As Form

Public Property Get g_Org_ID() As String
   g_Org_ID = mClsOrg.ORG_ID
End Property

Public Property Get g_F101_NO() As String
   g_F101_NO = s_F101_NO
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Let ReserveForm(pFrm As Form)
   Set mFrmReserve = pFrm
End Property

Public Property Let FromReserve(pData As Boolean)
   mBlnFromReserve = pData
End Property

Public Property Let P_ORG_CODE(P_ORG_CODE As String)
   s_Org_Code = P_ORG_CODE
End Property

Public Property Let P_ORG_ID(P_ORG_ID As String)
   m_Org_ID = P_ORG_ID
End Property

Public Property Let P_ORG_NAME(P_ORG_NAME As String)
   s_ORG_NAME = P_ORG_NAME
End Property

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(mskOrg, i)
   Call SetCtrlProperty(cmdFind, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetSmartTextBoxProperty(txtF101, i, , , gMaxLengthDocNo)
   
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdCalen, i)
   
   Call SetSmartTextBoxProperty(txtReqNo, i, , , gMaxLengthDocNo)
   Call SetSmartTextBoxProperty(txtAmt, i, , eCurrency)
   
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If smode = edit Then
   
      smode = Ready
      Call SetMode(Me, smode)
      Call SetLocalMode(smode)
      
      Call LoadGetF101
   ElseIf smode = Add Then
   
      smode = initial
      Call SetMode(Me, smode)
      Call SetLocalMode(smode)
      
      Call ClearField(True)
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

   smode = Add
   Call ClearField(True)
   
   setEnable (True)
   
   If gUser.ORG_CENTER = "Y" Then
      mskOrg.Enabled = True And (Not mBlnFromReserve)
      cmdFind.Enabled = True And (Not mBlnFromReserve)
   ElseIf gUser.ORG_CENTER = "N" Then
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
   
   mLock.UnlockUI
   
   If mskOrg.Visible And mskOrg.Enabled Then
      mskOrg.SetFocus
   ElseIf txtF101.Visible And txtF101.Enabled Then
      txtF101.SetFocus
   End If
   
   Call SetMode(Me, Add)
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, "พ.1-01") _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If DeleteData Then
      Call ClearField(True)
      
      Call SetMode(Me, initial)
      Call SetLocalMode(initial)
   End If
      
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   smode = edit
   setEnable (True)
   mskOrg.Enabled = False
   txtOrgName.Enabled = False
   cmdFind.Enabled = False
   
   Call SetMode(Me, edit)
   
   mLock.UnlockUI
   txtF101.SetFocus
      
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

   If mBlnFromReserve And s_F101_ID <> "" Then
      If Not mFrmReserve Is Nothing Then
         mFrmReserve.P_ORG_ID = mClsOrg.ORG_ID
         mFrmReserve.P_ORG_CODE = mClsOrg.ORG_FULLCODE
         Call mFrmReserve.GetOrgData(True)
         mFrmReserve.P_ORG_NAME = mClsOrg.Org_name
         mFrmReserve.P_F101_NO = Trim$(txtF101.text)
         mFrmReserve.P_F101_DATE = Trim$(mskDate.text)
         mFrmReserve.P_TOTAL_AMT = Trim$(txtAmt.text)
         mFrmReserve.P_F101_ID = s_F101_ID
         mFrmReserve.P_REQ_NO = Trim$(txtReqNo.text)
         mFrmReserve.P_F101_TYPE = gDOC_REQ_TYPE_A1
      End If
   End If
 
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, ONLY_CENTER_ORG)
      mLock.UnlockUI
   Exit Sub
   
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If smode = edit Then
      If Not EditData Then GoTo BEFORE_EXIT
      If Not LoadGetF101 Then GoTo BEFORE_EXIT
      Call SetMode(Me, Ready)
      
   ElseIf smode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      If Not LoadGetF101 Then GoTo BEFORE_EXIT
      Call SetMode(Me, Ready)
      m_Cancel = False
   End If
   
   If mBlnFromReserve Then
      cmdSearch.Visible = False
      cmdAdd.Visible = False
   End If
   
   Call setEnable(False)
      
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
Dim frm As frmACCS103s
Dim sOrgCode As String
Set frm = New frmACCS103s

   frm.g_Service_Option = "A"
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
   
      m_Org_ID = frm.g_Org_ID
      m_F101_NO = frm.g_F101_NO
      Call LoadGetF101
      Call setEnable(False)
      Call SetMode(Me, Ready)
   End If
   
   Unload frm
   
Set frm = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSearch_Click", gErrhandler.LastErrMsg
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

Private Function SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   If mBlnFromReserve Then
      cmdSearch.Visible = False
   End If
   
   Select Case ScrMode
      Case initial
         mskOrg.Enabled = False
         cmdFind.Enabled = False
      
         txtF101.Enabled = False
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         
         txtReqNo.Enabled = False
         txtAmt.Enabled = False
         txtRemark.Enabled = False
         
         If mBlnFromReserve And s_F101_ID <> "" Then
            cmdAdd.Visible = False
         End If
      Case Ready
         mskOrg.Enabled = False
         cmdFind.Enabled = False
      
         txtF101.Enabled = False
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         
         txtReqNo.Enabled = False
         txtAmt.Enabled = False
         txtRemark.Enabled = False
         If mBlnFromReserve Then
            cmdAdd.Visible = False
         End If
      Case Add
         If gUser.ORG_CENTER = "Y" And mClsOrg.ORG_ID = gUser.ORG_ID Then
            mskOrg.Enabled = True And (Not mBlnFromReserve)
            cmdFind.Enabled = True And (Not mBlnFromReserve)
         Else
            mskOrg.Enabled = False
            cmdFind.Enabled = False
         End If
      
         txtF101.Enabled = True
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         
         txtReqNo.Enabled = True
         txtAmt.Enabled = True
         txtRemark.Enabled = True
      Case edit
         If gUser.ORG_CENTER = "Y" And mClsOrg.ORG_ID = gUser.ORG_ID Then
            mskOrg.Enabled = True And (Not mBlnFromReserve)
            cmdFind.Enabled = True And (Not mBlnFromReserve)
         Else
            mskOrg.Enabled = False
            cmdFind.Enabled = False
         End If
      
         txtF101.Enabled = True
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         
         txtReqNo.Enabled = True
         txtAmt.Enabled = True
         txtRemark.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdSave.tag = "SAVE"

   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call SetMode(Me, initial)
   
   If mBlnFromReserve Then
      mClsOrg.ORG_ID = m_Org_ID
      mskOrg.text = s_Org_Code
      txtOrgName.text = s_ORG_NAME
      
      smode = Add
   Else
      Call SetDefaultUserOrg(mskOrg, txtOrgName, mClsOrg)
      
      smode = initial
   End If
   
   If Not GetOrg_Acc(mClsOrg, mskOrg) Then GoTo BEFORE_EXIT
      
   Call SetMode(Me, smode)
   Call SetLocalMode(smode)

   m_Cancel = True
   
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub setEnable(Val As Boolean)
On Error GoTo ErrHandle

   mskOrg.Enabled = Val And (Not mBlnFromReserve)
   txtAmt.Enabled = Val
   mskDate.Enabled = Val
   txtF101.Enabled = Val
   txtReqNo.Enabled = Val
   txtRemark.Locked = Not Val
   cmdFind.Enabled = Val
   cmdCalen.Enabled = Val
   txtRemark.Enabled = Val
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setEnable")
   Err.Raise gErrhandler.LastErrNo, "setEnable", gErrhandler.LastErrMsg
End Sub

Private Function LoadGetF101() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

Dim sF101in As String

   LoadGetF101 = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", m_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", m_F101_NO) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_GetF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
   s_F101_ID = SASDGetValue(gSaSc, rcode, "F101_ID")
   mClsOrg.ORG_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   
   s_Org_Code = SASDGetValue(gSaSc, rcode, "ORG_CODE")
   s_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   s_F101_NO = SASDGetValue(gSaSc, rcode, "F101_NO")
   s_F101_DATE = SASDGetValue(gSaSc, rcode, "F101_DATE")
   s_REQUEST_NO = SASDGetValue(gSaSc, rcode, "REQUEST_NO")
   s_TOTAL_AMT = SASDGetValue(gSaSc, rcode, "TOTAL_AMT")
   s_REMARK = SASDGetValue(gSaSc, rcode, "REMARK")
   s_DOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   s_CREATE_USER = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   s_CREATE_DATETIME = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   s_UPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   s_UPDATE_DATETIME = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   
   mskOrg.text = Format_Org(Unformat_Org(s_Org_Code))
   txtOrgName.text = s_ORG_NAME
   txtF101.text = s_F101_NO
   mskDate.text = ThaiDate(s_F101_DATE)
   txtAmt.text = s_TOTAL_AMT
   txtReqNo.text = s_REQUEST_NO
   txtRemark.text = s_REMARK
   txtCreateUser.text = s_CREATE_USER
   txtCreateDate.text = ThaiDate(s_CREATE_DATETIME)
   txtUpdateUser.text = s_UPDATE_USER
   txtUpdateDate.text = ThaiDate(s_UPDATE_DATETIME)
   
   LoadGetF101 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

   EditData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "F101_ID", s_F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", Trim$(txtF101.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_DATE", DateDMY2YMD(Trim$(mskDate.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQUEST_NO", Trim$(txtReqNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(Trim$(txtAmt.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BG_YEAR", modUtil.GetBudgetYear(mskDate.text)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_UpdF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   m_F101_NO = Trim$(txtF101.text)
   
   EditData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long

   InsertData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", Trim$(txtF101.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_DATE", DateDMY2YMD(Trim$(mskDate.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQUEST_NO", Trim$(txtReqNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtAmt.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", "N") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BG_YEAR", modUtil.GetBudgetYear(mskDate.text)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_InsF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   
   
   
   m_Org_ID = mClsOrg.ORG_ID
   m_F101_NO = Trim$(txtF101.text)
 
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

   DeleteData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_ID", s_F101_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_DelF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField(Optional ByVal DefaultUserOrg As Boolean = False)
On Error GoTo ErrHandle
Dim obj As control
   
'   If gUser.ORG_CENTER = "Y" Then
'      If Not smode = Add Then
'         mskOrg.text = gConstOrgAddressFormat
'         txtOrgName.text = ""
'      End If
'   End If
   
   txtF101.text = ""
   s_F101_ID = ""
   mskDate.text = gConstMskDate
   
   txtReqNo.text = ""
   txtAmt.text = ""
   txtRemark.text = ""
   
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

   If DefaultUserOrg Then
      If Not mBlnFromReserve Then
         Call SetDefaultUserOrg(mskOrg, txtOrgName, mClsOrg)
      End If
   End If
   
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS103 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If Trim$(mskOrg.text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      If gUser.ORG_CENTER = "Y" Then
         If Not GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG, False) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblOrg.Caption, "ต้องเป็นหน่วยงานส่วนกลางเท่านั้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg.Visible And mskOrg.Enabled Then
               mskOrg.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Else
         If Not GetOrg_Acc(mClsOrg, mskOrg, ONLY_NOT_CENTER_ORG, False) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, lblOrg.Caption, "ต้องเป็นหน่วยงานส่วนภูมิภาคเท่านั้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg.Visible And mskOrg.Enabled Then
               mskOrg.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      txtOrgName.text = mClsOrg.Org_name
   End If
   
   If Not Trim$(mskOrg.text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         mskOrg.text = mClsOrg.ORG_FULLCODE
         txtOrgName.text = mClsOrg.Org_name
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtF101.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblP101.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF101.Enabled = True And txtF101.Visible Then txtF101.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate.text, True, , lblDate.Caption) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Val(UnFormat_Number(txtAmt.text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmt.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmt.Visible And txtAmt.Enabled Then
         txtAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtOrgName.text = ""

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG) Then
         txtOrgName.text = mClsOrg.Org_name
         mskOrg.text = mClsOrg.ORG_FULLCODE
      Else
         mskOrg.text = gConstOrgFormat
         mClsOrg.ORG_ID = ""
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
