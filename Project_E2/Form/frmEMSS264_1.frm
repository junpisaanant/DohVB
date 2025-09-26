VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS264_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ประวัติการเปลี่ยน"
   ClientHeight    =   5910
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11610
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5910
   ScaleWidth      =   11610
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5820
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   11535
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         Caption         =   "ออก"
         Height          =   360
         Left            =   10200
         MaskColor       =   &H80000012&
         TabIndex        =   24
         Top             =   5370
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   30
         TabIndex        =   15
         Top             =   4980
         Width           =   11445
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   45
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   3540
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   9510
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   30
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   23
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label10 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   22
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label9 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8550
            TabIndex        =   21
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5670
            TabIndex        =   20
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1770
         Left            =   180
         TabIndex        =   4
         Top             =   3105
         Width           =   11175
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1890
            TabIndex        =   25
            Top             =   765
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1890
            TabIndex        =   14
            Top             =   1125
            Width           =   7035
            _ExtentX        =   12409
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtRenterParentName 
            Height          =   315
            Left            =   7650
            TabIndex        =   12
            Top             =   765
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   2610
            TabIndex        =   10
            Top             =   765
            Width           =   4515
            _ExtentX        =   7964
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtEndDate 
            Height          =   315
            Left            =   3555
            TabIndex        =   8
            Top             =   405
            Width           =   1050
            _ExtentX        =   1852
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtStartDate 
            Height          =   315
            Left            =   1890
            TabIndex        =   6
            Top             =   405
            Width           =   1050
            _ExtentX        =   1852
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            Locked          =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   1170
            TabIndex        =   13
            Top             =   1125
            Width           =   675
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สังกัด"
            Height          =   195
            Left            =   7230
            TabIndex        =   11
            Top             =   765
            Width           =   375
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสหน่วยงาน"
            Height          =   195
            Left            =   870
            TabIndex        =   9
            Top             =   765
            Width           =   975
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สิ้นสุด"
            Height          =   195
            Left            =   3105
            TabIndex        =   7
            Top             =   405
            Width           =   405
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เริ่มต้น"
            Height          =   195
            Index           =   1
            Left            =   1350
            TabIndex        =   5
            Top             =   405
            Width           =   495
         End
      End
      Begin EMS.SmartTextBox txtRenterNamePresent 
         Height          =   315
         Left            =   2175
         TabIndex        =   2
         Top             =   180
         Width           =   3030
         _ExtentX        =   5345
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         Locked          =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin GridEX20.GridEX grdDataDemo1 
         Height          =   2415
         Left            =   180
         TabIndex        =   3
         Top             =   675
         Width           =   11160
         _ExtentX        =   19685
         _ExtentY        =   4260
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS264_1.frx":0000
         FormatStyle(2)  =   "frmEMSS264_1.frx":015C
         FormatStyle(3)  =   "frmEMSS264_1.frx":020C
         FormatStyle(4)  =   "frmEMSS264_1.frx":02C0
         FormatStyle(5)  =   "frmEMSS264_1.frx":0398
         FormatStyle(6)  =   "frmEMSS264_1.frx":0450
         FormatStyle(7)  =   "frmEMSS264_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS264_1.frx":0550
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         Height          =   195
         Left            =   1455
         TabIndex        =   1
         Top             =   180
         Width           =   690
      End
   End
End
Attribute VB_Name = "frmEMSS264_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "ประวัติการเปลี่ยนชื่อ / รหัส"
Private Const MODULE_NAME = "frmEMSS264_1"
Private Const SCREEN_ID = "EMSS264_1"
Private mSCREEN_NO As String
Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private Const FilterPic = "CSV (*.csv)|*.csv"

Private bFromLoad As Boolean

Private mGridEXDemo1 As CGridEX
Private mArrayDemo1 As CgrdArray
Private mRenterID As String
Private mRenterName As String

Private Const CONST_COL_COUNT = 14

Private Const CONST_START_DATE = 0
Private Const CONST_END_DATE = 1
Private Const CONST_RENTER_CODE = 2
Private Const CONST_RENTER_FIRST_NAME = 3
Private Const CONST_REMARK = 4


Private Const CONST_RENTER_ID = 5
Private Const CONST_RENTER_TITLE_NAME = 6
Private Const CONST_RENTER_LAST_NAME = 7
Private Const CONST_RENTER_PARENT_ID = 8

Private Const CONST_CREATE_USER = 9
Private Const CONST_CREATE_DATETIME = 10
Private Const CONST_UPDATE_USER = 11
Private Const CONST_UPDATE_DATETIME = 12
Private Const CONST_RENTER_PARENT_NAME = 13



Private m_OPTION_STATUS As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

'Private m_RENTER_ID As Boolean
Public Property Let gRENTER_ID(pData As String)
   mRenterID = pData
End Property

Public Property Let gRENTER_NAME(pData As String)
   mRenterName = pData
End Property

'================================== Sub Program ==================================

Private Sub InitGridDemo1()
On Error GoTo ErrHandle
   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotalWidth As Long
   Set mArrayDemo1 = New CgrdArray
   Set mGridEXDemo1 = New CGridEX
   
   Call modUtil.Grid_Init_Default(grdDataDemo1, False, True, True)
   
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่ม", 3, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุด", 3, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 6, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 5, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
  
   m_TotalWidth = 20
   
   Call modUtil.CrateGrid(grdDataDemo1, m_GXColumns, m_TotalWidth, 150)
   Call mArrayDemo1.init(CONST_COL_COUNT)
   Call mGridEXDemo1.InitObject(grdDataDemo1, mArrayDemo1, , False)
   
   grdDataDemo1.Columns(1).Width = 990
   grdDataDemo1.Columns(2).Width = 1110
   grdDataDemo1.Columns(3).Width = 2300
   grdDataDemo1.Columns(4).Width = 3465
   grdDataDemo1.Columns(5).Width = 3435

   mGridEXDemo1.AutoSortColumn = False
   mGridEXDemo1.NotColumnResize = True
   
'   grdDataDemo1.FrozenColumns = 2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub LoadGridDataDemo1()
'   Dim pData(5) As String
'
'   mArrayDemo1.Clear
'
'   pData(0) = "01/01/2553"
'   pData(1) = ""
'   pData(2) = "240-00"
'   pData(3) = "สำนักเครื่องกลและสื่อสาร"
'   pData(4) = ""
'
'   mArrayDemo1.Add (pData)
'
'   mGridEXDemo1.Rebind
'End Sub

'=================================================================================

'===================================== Event =====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim i As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
 
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Me.tag = mSCREEN_NO
'   cmdAdd.Tag = "ADD"
'   cmdEdit.Tag = "EDIT"
'   cmdDelete.Tag = "DELETE"
'   cmdSearch.Tag = "SEARCH"
'   cmdDoc_no.Tag = "SEARCH"
'   cmdPrint.Tag = "PRINT"

   Call InitForm_Style(Me, True, True, True)
   iMode = Initial
   
   Call InitGridDemo1
   
   Call GetDataRenterID
   
   Call LoadData
   'Call LoadGridDataDemo1
  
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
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

'=================================================================================


Private Function GetDataRenterID() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS264

   Set frm = New frmEMSS264
   
   mRenterID = mRenterID
   mRenterName = mRenterName
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "myCmdDelete")
   Err.Raise gErrhandler.LastErrNo, "myCmdEdit", gErrhandler.LastErrMsg
End Function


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

Dim pTmp1 As String

   pTmp1 = ""
   LoadData = False

   mArrayDemo1.Clear
   mGridEXDemo1.Rebind
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then
      GoTo BEFORE_EXIT
   End If
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_LstEngineType", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstEngineType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E2_LstRenterHis", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")

   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         If bFromLoad = True Then GoTo BEFORE_EXIT
         gDetail = pMsg
         MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If

   'sData = gSASc.SASDGetValue(rcode, "ROWS")
   sData = gSASc.SASDGetValue(rcode, "RECORD_COUNT")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      'If gSASc.SASDGetValue(rcode, "EN_TYPE_CODE" & "[" & i & "]") = "6" Then
         
         'pData(CONST_SEQ_NUMBER) = i + 1
         pData(CONST_RENTER_ID) = gSASc.SASDGetValue(rcode, "RENTER_ID" & "[" & i & "]")
         pData(CONST_START_DATE) = UserDate(gSASc.SASDGetValue(rcode, "START_DATE" & "[" & i & "]"))
         pData(CONST_END_DATE) = UserDate(gSASc.SASDGetValue(rcode, "END_DATE" & "[" & i & "]"))
         pData(CONST_RENTER_CODE) = gSASc.SASDGetValue(rcode, "RENTER_CODE" & "[" & i & "]")
         pData(CONST_RENTER_TITLE_NAME) = gSASc.SASDGetValue(rcode, "RENTER_TITLE_NAME" & "[" & i & "]")
         pData(CONST_RENTER_FIRST_NAME) = gSASc.SASDGetValue(rcode, "RENTER_FIRST_NAME" & "[" & i & "]")
         pData(CONST_RENTER_LAST_NAME) = gSASc.SASDGetValue(rcode, "RENTER_LAST_NAME" & "[" & i & "]")
         
         pData(CONST_RENTER_PARENT_ID) = gSASc.SASDGetValue(rcode, "RENTER_PARENT_ID" & "[" & i & "]")
         pData(CONST_RENTER_PARENT_NAME) = gSASc.SASDGetValue(rcode, "RENTER_PARENT_NAME" & "[" & i & "]")
         pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "RENTER_REMARK" & "[" & i & "]")
         
         pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
         pData(CONST_CREATE_DATETIME) = gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
         pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
         pData(CONST_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
         
         
                  
         mArrayDemo1.Add pData
      'End If
   Next i
   
   txtRenterNamePresent.Text = mRenterName

   mGridEXDemo1.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub grdDataDemo1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mArrayDemo1 Is Nothing Then
      If mArrayDemo1.ItemCount > 0 Then
        
        txtStartDate.Text = mArrayDemo1(grdDataDemo1.row, CONST_START_DATE)
        txtEndDate.Text = mArrayDemo1(grdDataDemo1.row, CONST_END_DATE)
        mskOrg.Text = mArrayDemo1(grdDataDemo1.row, CONST_RENTER_CODE)
        txtRenterName.Text = mArrayDemo1(grdDataDemo1.row, CONST_RENTER_FIRST_NAME)
        txtRenterParentName.Text = mArrayDemo1(grdDataDemo1.row, CONST_RENTER_PARENT_NAME)
        txtRemark.Text = mArrayDemo1(grdDataDemo1.row, CONST_REMARK)
        
         txtCreateUser.Text = mArrayDemo1(grdDataDemo1.row, CONST_CREATE_USER)
         txtCreateDate.Text = mArrayDemo1(grdDataDemo1.row, CONST_CREATE_DATETIME)
         txtUpdateUser.Text = mArrayDemo1(grdDataDemo1.row, CONST_UPDATE_USER)
         txtUpdateDate.Text = mArrayDemo1(grdDataDemo1.row, CONST_UPDATE_DATETIME)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdDataDemo1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'==================================== Button =====================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================================================================



