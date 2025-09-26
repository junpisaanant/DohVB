VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS103s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการบันทึก พ.1-01 [frmACCS103s]"
   ClientHeight    =   6315
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6315
   ScaleWidth      =   9225
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   5930
      Left            =   60
      TabIndex        =   16
      Top             =   -90
      Width           =   9105
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1875
         Left            =   90
         TabIndex        =   17
         Top             =   120
         Width           =   8925
         Begin VB.ComboBox cboDocStatus 
            Height          =   315
            Left            =   4665
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   690
            Width           =   1900
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7590
            TabIndex        =   12
            Top             =   720
            Width           =   1215
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2960
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1060
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen_to 
            Height          =   315
            Left            =   5850
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   1060
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7590
            TabIndex        =   11
            Top             =   320
            Width           =   1215
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2540
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   320
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1785
            TabIndex        =   3
            Top             =   690
            Width           =   1905
            _ExtentX        =   3360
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
         Begin MSMask.MaskEdBox mskDate_From 
            Height          =   315
            Left            =   1785
            TabIndex        =   5
            Top             =   1060
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_To 
            Height          =   315
            Left            =   4665
            TabIndex        =   7
            Top             =   1065
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2940
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   320
            Width           =   4260
            _ExtentX        =   7514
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
            Left            =   1785
            TabIndex        =   0
            Top             =   320
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAmt_From 
            Height          =   315
            Left            =   1785
            TabIndex        =   9
            Top             =   1440
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtAmt_To 
            Height          =   315
            Left            =   4665
            TabIndex        =   10
            Top             =   1440
            Width           =   1900
            _ExtentX        =   3360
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
         Begin VB.Label lblDocStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4080
            TabIndex        =   24
            Top             =   750
            Width           =   465
         End
         Begin VB.Label lblAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   23
            Top             =   1500
            Width           =   765
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4365
            TabIndex        =   22
            Top             =   1500
            Width           =   180
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   855
            TabIndex        =   21
            Top             =   1120
            Width           =   810
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4365
            TabIndex        =   20
            Top             =   1120
            Width           =   180
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   19
            Top             =   750
            Width           =   855
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   18
            Top             =   380
            Width           =   690
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3770
         Left            =   90
         TabIndex        =   13
         Top             =   2040
         Width           =   8925
         _ExtentX        =   15743
         _ExtentY        =   6641
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS103s.frx":0000
         FormatStyle(2)  =   "frmACCS103s.frx":015C
         FormatStyle(3)  =   "frmACCS103s.frx":020C
         FormatStyle(4)  =   "frmACCS103s.frx":02C0
         FormatStyle(5)  =   "frmACCS103s.frx":0398
         FormatStyle(6)  =   "frmACCS103s.frx":0450
         FormatStyle(7)  =   "frmACCS103s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS103s.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7830
      TabIndex        =   15
      Top             =   5880
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   14
      Top             =   5880
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS103s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS103s"
Private Const SCREEN_ID = "ACCS103s"
Private Const TITLE_NAME = "ข้อมูลการบันทึก พ.1-01"
Private CountAct As Long

Private m_Org_name As String
Private m_Org_Code As String
Private m_F101_ID As String
Private m_Org_ID As String
Private m_F101_NO As String
Private m_F101_DATE As String
Private m_REQUEST_NO As String
Private m_TOTAL_AMT As String
Private m_Remark As String
Private m_DOC_STATUS As String

'For Return To ACCS104
Private S104_ORG_CDOE As String
Private S104_ORG_ID As String
Private S104_ORG_NAME As String
Private S104_F101_NO As String
Private S104_F101_DATE As String
Private S104_TOTAL_AMT As String
Private S104_F101_ID As String
Private S104_F101_TYPE As String
Private S104_REQ_NO As String
Private S104_REQ_TYPE As String
Private S104_C_BUDGET_NAME As String
Private S104_C_BUDGET_POS As String
Private S104_C_BUDGET_DATE As String

Private Enum COL_ForReserve
   C_F101_DATE = 0
   C_F101_NO
   C_REQ_NO
   C_TOTAL_AMT
   C_REQ_TYPE
   C_PROCURE_METHOD
   C_F101_TYPE
   C_F101_ID
   C_CONTROL_BUDGET_NAME
   C_CONTROL_BUDGET_POS
   C_CONTROL_BUDGET_DATE
   C_COUNT
End Enum

Private Enum COL
   C_F101_DATE = 0
   C_F101_NO
   C_REQUEST_NO
   C_TOTAL_AMT
   
   C_DOC_STATUS
   C_REMARK
   
   C_F101_ID
   C_ORG_ID
   C_CONTROL_BUDGET_NAME
   C_CONTROL_BUDGET_POS
   C_CONTROL_BUDGET_DATE
   count
End Enum

Private iMode As Enum_ScrMode

Private s_frm_flag As String
Private sSERVICE_OPTION As String
Private sOrg_ID As String
Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean
Dim m_Cancel As Boolean
Private cusCode As String
Private cusName As String

Public Property Let g_Service_Option(g_Service_Option As String)
   sSERVICE_OPTION = g_Service_Option
End Property

Public Property Let g_FRM_FLAG(g_FRM_FLAG As String)
   s_frm_flag = g_FRM_FLAG
End Property

Public Property Let P_ORG_CODE(P_ORG_CODE As String)
   mskOrg.text = P_ORG_CODE
End Property

Public Property Let P_ORG_ID(P_ORG_ID As String)
   sOrg_ID = P_ORG_ID
End Property
Public Property Let P_ORG_NAME(P_ORG_NAME As String)
   txtOrgName.text = P_ORG_NAME
End Property

Public Property Get P_ORG_CODE_OUT()
   P_ORG_CODE_OUT = m_Org_Code
End Property

Public Property Get P_ORG_ID_OUT()
   P_ORG_ID_OUT = m_Org_ID
End Property

Public Property Get P_ORG_NAME_OUT()
   P_ORG_NAME_OUT = m_Org_name
End Property

Public Property Get g_Org_ID() As String
   g_Org_ID = m_Org_ID
End Property

Public Property Get g_F101_DATE() As String
   g_F101_DATE = m_F101_DATE
End Property

Public Property Get g_F101_NO() As String
   g_F101_NO = m_F101_NO
End Property

Public Property Get g_F101_ID() As String
   g_F101_ID = m_F101_ID
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

'Property For Send to ACCS104 Only
Public Property Get P_104_ORG_CODE() As String
   P_104_ORG_CODE = S104_ORG_CDOE
End Property

Public Property Get P_104_ORG_ID() As String
   P_104_ORG_ID = S104_ORG_ID
End Property

Public Property Get P_104_ORG_NAME() As String
   P_104_ORG_NAME = S104_ORG_NAME
End Property

Public Property Get P_104_F101_NO() As String
   P_104_F101_NO = S104_F101_NO
End Property

Public Property Get P_104_F101_DATE() As String
   P_104_F101_DATE = S104_F101_DATE
End Property

Public Property Get P_104_TOTAL_AMT() As String
   P_104_TOTAL_AMT = S104_TOTAL_AMT
End Property

Public Property Get P_104_F101_ID() As String
   P_104_F101_ID = S104_F101_ID
End Property

Public Property Get P_104_F101_TYPE() As String
   P_104_F101_TYPE = S104_F101_TYPE
End Property

Public Property Get P_104_REQ_NO() As String
   P_104_REQ_NO = S104_REQ_NO
End Property

Public Property Get P_104_C_BUDGET_NAME() As String
   P_104_C_BUDGET_NAME = S104_C_BUDGET_NAME
End Property

Public Property Get P_104_C_BUDGET_POS() As String
   P_104_C_BUDGET_POS = S104_C_BUDGET_POS
End Property

Public Property Get P_104_C_BUDGET_DATE() As String
   P_104_C_BUDGET_DATE = S104_C_BUDGET_DATE
End Property


'END

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   iMode = initial
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   Err.Raise gErrhandler.LastErrNo, "cboDocStatus_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
   Call ClearField
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      m_Org_Code = mClsOrg.ORG_FULLCODE

      Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, ONLY_CENTER_ORG)
      mLock.UnlockUI
      
      If mClsOrg.ORG_FULLCODE <> m_Org_Code Then
         Call ClearGrid
      End If
      
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   iMode = initial
   Call SetLocalMode(iMode)
   
   If s_frm_flag = "104" Then
      If Not LoadForReserve Then GoTo BEFORE_EXIT
   Else
      If Not LoadData Then GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If grdData.Rowcount < 1 Then
      cmdSelect.Enabled = False
   Else
      cmdSelect.Enabled = True
   End If
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_Cancel = True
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   If gUser.ORG_CENTER = "Y" Then
      mskOrg.text = gConstOrgAddressFormat
      txtOrgName.text = ""
      Set mClsOrg = New clsOrg
   End If
   
   mskDate_From.text = gConstMskDate
   mskDate_To.text = gConstMskDate
   
   txtDocNo.text = ""
   
   txtAmt_From.text = ""
   txtAmt_To.text = ""
   
   If s_frm_flag = "104" Then
      cboDocStatus.listindex = 2
      cboDocStatus.Enabled = False
   ElseIf s_frm_flag = "106" Then
      cboDocStatus.listindex = 1
      cboDocStatus.Enabled = False
   Else
      cboDocStatus.listindex = 0
   End If
   
   Call ClearGrid
      
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   m_F101_ID = mCArray(grdData.row, COL.C_F101_ID)
   m_Org_ID = mCArray(grdData.row, COL.C_ORG_ID)
   m_F101_NO = mCArray(grdData.row, COL.C_F101_NO)
   m_F101_DATE = mCArray(grdData.row, COL.C_F101_DATE)
   m_REQUEST_NO = mCArray(grdData.row, COL.C_REQUEST_NO)
   m_TOTAL_AMT = mCArray(grdData.row, COL.C_TOTAL_AMT)
   m_Remark = mCArray(grdData.row, COL.C_REMARK)
   m_DOC_STATUS = mCArray(grdData.row, COL.C_DOC_STATUS)
   m_Org_Code = Unformat_Org(Trim$(mskOrg.text))
   m_Org_name = Trim$(txtOrgName.text)
   
   If s_frm_flag = "104" And mCArray(grdData.row, COL_ForReserve.C_F101_NO) <> "" Then
   
      S104_ORG_CDOE = mClsOrg.ORG_FULLCODE
      S104_ORG_ID = mClsOrg.ORG_ID
      S104_ORG_NAME = mClsOrg.Org_Name
      S104_F101_NO = mCArray(grdData.row, COL_ForReserve.C_F101_NO)
      S104_F101_DATE = mCArray(grdData.row, COL_ForReserve.C_F101_DATE)
      S104_TOTAL_AMT = mCArray(grdData.row, COL_ForReserve.C_TOTAL_AMT)
      S104_F101_ID = mCArray(grdData.row, COL_ForReserve.C_F101_ID)
      S104_F101_TYPE = mCArray(grdData.row, COL_ForReserve.C_F101_TYPE)
      S104_REQ_NO = mCArray(grdData.row, COL_ForReserve.C_REQ_NO)
      S104_C_BUDGET_NAME = mCArray(grdData.row, COL_ForReserve.C_CONTROL_BUDGET_NAME)
      S104_C_BUDGET_POS = mCArray(grdData.row, COL_ForReserve.C_CONTROL_BUDGET_POS)
      S104_C_BUDGET_DATE = mCArray(grdData.row, COL_ForReserve.C_CONTROL_BUDGET_DATE)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   m_Cancel = False
   
   Call SelectData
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen.Visible = True
   cmdCalen_to.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen_to.Visible = True

   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   cboDocStatus.Clear
   cboDocStatus.AddItem "ทั้งหมด"
   cboDocStatus.AddItem "ดำเนินการต่อแล้ว"
   cboDocStatus.AddItem "ยังไม่ดำเนินการต่อ"
   cboDocStatus.listindex = 0
   
   If s_frm_flag = "104" Then
      cboDocStatus.listindex = 2
      cboDocStatus.Enabled = False
   ElseIf s_frm_flag = "106" Then
      cboDocStatus.listindex = 1
      cboDocStatus.Enabled = False
   Else
      mClsOrg.ORG_ID = gUser.ORG_ID
      mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName.text = gUser.Org_Name
   End If
   
   If gUser.ORG_CENTER = "N" Then
      cmdFind.Enabled = False
      mskOrg.Enabled = False
   End If
   cmdSelect.Enabled = False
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

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate_From)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate_From.Enabled Then mskDate_From.SetFocus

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

Private Sub CmdCalen_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate_To)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate_To.Enabled Then mskDate_To.SetFocus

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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-01", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   
   m_TotalWidth = 17
   
   If s_frm_flag <> "104" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 6, jgexAlignLeft)
      m_TotalWidth = m_TotalWidth + 4
   End If

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_DATE_FROM", DateDMY2YMD(Trim$(mskDate_From.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_DATE_TO", DateDMY2YMD(Trim$(mskDate_To.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   
   If UnFormat_Number(txtAmt_From.text) <> "0.00" And txtAmt_From.text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_FROM", UnFormat_Number(Trim$(txtAmt_From.text))) Then GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtAmt_To.text) <> "0.00" And txtAmt_To.text <> "" Then
      If UnFormat_Number(txtAmt_From.text) = "0.00" Or txtAmt_From.text = "" Then
            If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_FROM", "0.00") Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_TO", UnFormat_Number(Trim$(txtAmt_To.text))) Then GoTo BEFORE_EXIT
   End If
   
   If cboDocStatus.listindex = 1 Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", "Y") Then GoTo BEFORE_EXIT
   ElseIf cboDocStatus.listindex = 2 Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", "N") Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.CallService(gSaSc, "A1_LstF101", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.C_F101_ID, "F101_ID")
   Call cls.SetValue(COL.C_ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.C_F101_NO, "F101_NO")
   Call cls.SetValue(COL.C_F101_DATE, "F101_DATE")
   Call cls.SetValue(COL.C_REQUEST_NO, "REQUEST_NO")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_DOC_STATUS, "DOC_STATUS")
  
   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To Rowcount - 1
      
      pData(COL.C_F101_DATE) = ThaiDate(cls.GetValue(COL.C_F101_DATE))
      pData(COL.C_F101_NO) = cls.GetValue(COL.C_F101_NO)
      pData(COL.C_REQUEST_NO) = cls.GetValue(COL.C_REQUEST_NO)
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      If cls.GetValue(COL.C_DOC_STATUS) = "Y" Then
         pData(COL.C_DOC_STATUS) = "ดำเนินการต่อแล้ว"
      Else
         pData(COL.C_DOC_STATUS) = "ยังไม่ดำเนินการ"
      End If
      pData(COL.C_F101_ID) = cls.GetValue(COL.C_F101_ID)
      pData(COL.C_ORG_ID) = cls.GetValue(COL.C_ORG_ID)
      mCArray.Add pData

   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadForReserve() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   LoadForReserve = False
   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate_From.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate_To.text))) Then GoTo BEFORE_EXIT
   
   If UnFormat_Number(txtAmt_From.text) <> "0.00" And txtAmt_From.text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_FROM", UnFormat_Number(Trim$(txtAmt_From.text))) Then GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtAmt_To.text) <> "0.00" And txtAmt_To.text <> "" Then
      If UnFormat_Number(txtAmt_From.text) = "0.00" Or txtAmt_From.text = "" Then
            If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_FROM", "0.00") Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_TO", UnFormat_Number(Trim$(txtAmt_To.text))) Then GoTo BEFORE_EXIT
   End If
   If Not CallService(gSaSc, "A1_LstForReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RESERVE_RCNT"))
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, Rowcount, COL_ForReserve.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   ReDim pData(COL_ForReserve.C_COUNT) As String
     
   For i = 0 To Rowcount - 1
      Call cls.SetValue(i, "RESERVE_REC")
      
      pData(COL_ForReserve.C_F101_ID) = cls.GetValue(i)
      pData(COL_ForReserve.C_F101_TYPE) = cls.GetValue(i)
      pData(COL_ForReserve.C_F101_NO) = cls.GetValue(i)
      pData(COL_ForReserve.C_F101_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL_ForReserve.C_REQ_TYPE) = cls.GetValue(i)
      pData(COL_ForReserve.C_PROCURE_METHOD) = cls.GetValue(i)
      pData(COL_ForReserve.C_TOTAL_AMT) = Format_Money(cls.GetValue(i))
      pData(COL_ForReserve.C_CONTROL_BUDGET_NAME) = cls.GetValue(i)
      pData(COL_ForReserve.C_CONTROL_BUDGET_POS) = cls.GetValue(i)
      pData(COL_ForReserve.C_CONTROL_BUDGET_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL_ForReserve.C_REQ_NO) = StrReverse(Replace(StrReverse(Replace(SASDGetValue_Array(gSaSc, rcode, "REQUEST_NO", i), "|", ", ")), ",", "", 1, 1))
      mCArray.Add pData
   Next i

   mCGridEX.Rebind

   LoadForReserve = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadForReserve")
   Err.Raise gErrhandler.LastErrNo, "LoadForReserve", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS103s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   m_Cancel = False
   
   Call SelectData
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Trim$(mskOrg.text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(mskOrg.text) = gConstOrgFormat Then
      If gUser.ORG_CENTER = "Y" Then
         If Not GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG) Then
            mLock.UnlockUI
            If mskOrg.Visible And mskOrg.Enabled Then
               mskOrg.text = gConstOrgAddressFormat
               mskOrg.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Else
         If Not GetOrg_Acc(mClsOrg, mskOrg) Then
            mLock.UnlockUI
            If mskOrg.Visible And mskOrg.Enabled Then
               mskOrg.text = gConstOrgAddressFormat
               mskOrg.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      txtOrgName.text = mClsOrg.Org_Name
   End If
      
   If Not AccValidate_Date_FromTo_Ex(mskDate_From, mskDate_To, "วันที่(จาก) ", "วันที่ (ถึง) ") Then
      mLock.UnlockUI
      If mskDate_From.Visible And mskDate_From.Enabled Then mskDate_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate_From.text <> gConstMskDate And mskDate_To.text = gConstMskDate Then
      mskDate_To.text = mskDate_From.text
   End If
   
   If UnFormat_Number(txtAmt_From.text) <> "0.00" And UnFormat_Number(txtAmt_To.text) = "0.00" Then
      txtAmt_To.text = txtAmt_From.text
   End If
   
   If Not CheckFromTo(UnFormat_Number(txtAmt_From.text), UnFormat_Number(txtAmt_To.text), "จำนวนเงินจาก", "จำนวนเงินถึง") Then
      mLock.UnlockUI
      txtAmt_From.SetFocus
      GoTo BEFORE_EXIT
   End If
     
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_From_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   iMode = initial
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_From_Change")
   Err.Raise gErrhandler.LastErrNo, "mskDate_From_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_To_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   iMode = initial
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_Change")
   Err.Raise gErrhandler.LastErrNo, "mskDate_To_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_GotFocus")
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
   sOrg_ID = ""
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   iMode = initial
   Call SetLocalMode(iMode)
      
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

   m_Org_Code = mClsOrg.ORG_FULLCODE
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG) Then
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
      Else
         mskOrg.text = gConstOrgFormat
         mClsOrg.ORG_ID = ""
      End If
      If mClsOrg.ORG_FULLCODE <> m_Org_Code Then
         Call ClearGrid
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

Private Sub txtAmt_From_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   iMode = initial
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmt_From_Change")
   Err.Raise gErrhandler.LastErrNo, "txtAmt_From_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtAmt_To_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   iMode = initial
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmt_To_Change")
   Err.Raise gErrhandler.LastErrNo, "txtAmt_To_Change", gErrhandler.LastErrMsg
End Sub


Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo_Change", gErrhandler.LastErrMsg
End Sub

