VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD09 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7170
   ClientLeft      =   1740
   ClientTop       =   2355
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7170
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   570
      Left            =   60
      TabIndex        =   11
      Top             =   6555
      Width           =   11445
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   12
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   120
         TabIndex        =   9
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   45
      TabIndex        =   10
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2145
         Left            =   120
         TabIndex        =   13
         Top             =   120
         Width           =   11280
         Begin VB.ComboBox cboProductType 
            Height          =   315
            ItemData        =   "frmEMSSD09.frx":0000
            Left            =   4155
            List            =   "frmEMSSD09.frx":0028
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   240
            Width           =   2145
         End
         Begin VB.ComboBox cboOfType 
            Height          =   315
            Left            =   1950
            TabIndex        =   28
            Text            =   "cboOfType"
            Top             =   600
            Width           =   5430
         End
         Begin EMS.SmartTextBox txtOfName 
            Height          =   315
            Left            =   1950
            TabIndex        =   22
            Top             =   1335
            Width           =   5430
            _ExtentX        =   9578
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtEndCode 
            Height          =   315
            Index           =   1
            Left            =   5820
            TabIndex        =   21
            Top             =   960
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtBeginCode 
            Height          =   315
            Index           =   1
            Left            =   4875
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   960
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtEndCode 
            Height          =   315
            Index           =   0
            Left            =   2895
            TabIndex        =   19
            Top             =   960
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtBeginCode 
            Height          =   315
            Index           =   0
            Left            =   1950
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   960
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   7110
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1710
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9870
            TabIndex        =   7
            Top             =   240
            Width           =   1185
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9870
            TabIndex        =   8
            Top             =   680
            Width           =   1185
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2660
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   1710
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   3060
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   1710
            Width           =   2985
            _ExtentX        =   5265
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1950
            TabIndex        =   0
            Top             =   240
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   1950
            TabIndex        =   1
            Top             =   1710
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAdderss2 
            Height          =   315
            Left            =   7515
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1710
            Width           =   2985
            _ExtentX        =   5265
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
         Begin MSMask.MaskEdBox MskAddress2 
            Height          =   315
            Left            =   6420
            TabIndex        =   4
            Top             =   1710
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblProductType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กลุ่มครุภัณท์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3195
            TabIndex        =   31
            Top             =   300
            Width           =   840
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อครุภัณฑ์"
            Height          =   195
            Left            =   1125
            TabIndex        =   27
            Top             =   1395
            Width           =   750
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "-"
            Height          =   195
            Left            =   5660
            TabIndex        =   26
            Top             =   1020
            Width           =   45
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   4570
            TabIndex        =   25
            Top             =   1020
            Width           =   180
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "-"
            Height          =   195
            Left            =   2750
            TabIndex        =   24
            Top             =   1020
            Width           =   45
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขครุภัณฑ์"
            Height          =   195
            Left            =   675
            TabIndex        =   23
            Top             =   1020
            Width           =   1200
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทครุภัณฑ์"
            Height          =   195
            Left            =   765
            TabIndex        =   17
            Top             =   660
            Width           =   1110
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6120
            TabIndex        =   16
            Top             =   1770
            Width           =   180
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   570
            TabIndex        =   15
            Top             =   300
            Width           =   1305
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   615
            TabIndex        =   14
            Top             =   1770
            Width           =   1260
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4170
         Left            =   120
         TabIndex        =   29
         Top             =   2280
         Width           =   11280
         _ExtentX        =   19897
         _ExtentY        =   7355
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSSD09.frx":009A
         FormatStyle(2)  =   "frmEMSSD09.frx":01F6
         FormatStyle(3)  =   "frmEMSSD09.frx":02A6
         FormatStyle(4)  =   "frmEMSSD09.frx":035A
         FormatStyle(5)  =   "frmEMSSD09.frx":0432
         FormatStyle(6)  =   "frmEMSSD09.frx":04EA
         ImageCount      =   0
         PrinterProperties=   "frmEMSSD09.frx":05CA
      End
   End
End
Attribute VB_Name = "frmEMSSD09"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD09"
Private Const SCREEN_ID = "EMSSD09"
Private Const TITLE_NAME = "สืบค้นข้อมูลบัญชีครุภัณฑ์  ที่ควรจำหน่าย (จน.5) "
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Dim mRowCount As Long

Private Const CONST_TEXT_ALL As String = "ทั้งหมด"

Private Type OffEqType
   id As String
   Code As String
   name As String
   Remark As String
   UseFlag As String
   CreateDateTime As String
   CreateUser As String
   UpdateUser As String
   UpdateDatetime As String
End Type

Private pDataOffEq() As OffEqType

Private Enum COL
  C_ORG_CODE = 1
  C_ORG_SUBCODE
  C_ORG_NAME
  C_TYPE_CODE
  C_TYPE_NAME
  C_ASSET_NAME
  C_ITEM_NO
  C_MAKE_NAME
  C_QUANTITY
  C_UNIT_PRICE
  C_TOTAL_PRICE
  C_JN5_DOC_NO
  C_JN5_DOC_DATE
  C_JN6_DOC_DATE
  C_OPINION_REMARK
  C_JN5_REMARK
  C_COUNT
End Enum

Private Enum GRD
  G_ORG_NAME
  G_OFF_EQ_TYPE_CODE
  G_OFF_EQ_TYPE_NAME
  G_OFF_EQ_MAKE_NAME
  G_ASSET_OFF_EQ_NAME
  G_OFF_EQ_NO
  G_QUANTITY
  G_UNIT_PRICE
  G_TOTAL_PRICE
  G_JN5_DOC_NO
  G_JN5_DOC_DATE
  G_JN6_DOC_DATE
  G_OPINION_REMARK
  G_JN5_REMARK
End Enum

Private Sub cboOfType_Click()
On Error GoTo errHandle
    
   txtBeginCode(0).Text = pDataOffEq(cboOfType.listindex).Code
   txtBeginCode(1).Text = pDataOffEq(cboOfType.listindex).Code
   If cboOfType.Text = CONST_TEXT_ALL Then
      txtEndCode(0).Text = ""
      txtEndCode(1).Text = ""
      txtBeginCode(0).Text = ""
      txtBeginCode(1).Text = ""
      txtEndCode(0).Locked = True
      txtEndCode(1).Locked = True
   Else
      txtEndCode(0).Locked = False
      txtEndCode(1).Locked = False
   End If
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadCboData()
On Error GoTo errHandle

   cboProductType.Clear
   cboProductType.AddItem ("ครุภัณฑ์สำนักงาน")
   cboProductType.AddItem ("ครุภัณฑ์สำรวจ")
   cboProductType.listindex = 0
   
'   Call LoadCboOffEqType(cboOfType, pDataOffEq, True)
'   cboOfType.listindex = cboOfType.ListCount - 1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "loadCboData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadCboOffEqType(cbo As ComboBox, ByRef pDataOffEq() As OffEqType, Optional ByVal isAll As Boolean, Optional ShowDataNotFoundMsg As Boolean = True) As Boolean
On Error GoTo errHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim count As Long

   LoadCboOffEqType = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_LstOffEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowDataNotFoundMsg) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, 9, rcode)

   Call cls.SetValue(0, "OFF_EQ_TYPE_ID")
   Call cls.SetValue(1, "OFF_EQ_TYPE_CODE")
   Call cls.SetValue(2, "OFF_EQ_TYPE_NAME")
   Call cls.SetValue(3, "REMARK")
   Call cls.SetValue(4, "USE_FLAG")
   Call cls.SetValue(5, "CREATE_USER")
   Call cls.SetValue(6, "CREATE_DATETIME")
   Call cls.SetValue(7, "UPDATE_USER")
   Call cls.SetValue(8, "UPDATE_DATETIME")
   count = 0
   cbo.Clear
   For i = 0 To Rowcount - 1
      ReDim Preserve pDataOffEq(count + 1) As OffEqType

      pDataOffEq(count).id = cls.GetValue(0)
      pDataOffEq(count).Code = cls.GetValue(1)
      pDataOffEq(count).name = cls.GetValue(2)
      pDataOffEq(count).Remark = cls.GetValue(3)
      pDataOffEq(count).UseFlag = cls.GetValue(4)
      pDataOffEq(count).CreateUser = cls.GetValue(5)
      pDataOffEq(count).CreateDateTime = cls.GetValue(6)
      pDataOffEq(count).UpdateUser = cls.GetValue(7)
      pDataOffEq(count).UpdateDatetime = cls.GetValue(8)

      cbo.AddItem pDataOffEq(count).name
      count = count + 1
'      If pDataOffEq(count).UseFlag = "Y" Then
'      End If

   Next i

   If isAll Then
      cbo.AddItem CONST_TEXT_ALL
   End If

If cbo.ListCount > 0 Then
   LoadCboOffEqType = True
End If

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
errHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboOffEqType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboOffEqType", gErrhandler.LastErrMsg
End Function

Private Function LoadCboSurveyType(cbo As ComboBox, ByRef pDataSurvey() As OffEqType, Optional ByVal isAll As Boolean, Optional ShowDataNotFoundMsg As Boolean = True) As Boolean
On Error GoTo errHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim count As Long
   
   LoadCboSurveyType = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_LstSurveyType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowDataNotFoundMsg) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
      
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, 9, rcode)

   Call cls.SetValue(0, "SURVEY_TYPE_ID")
   Call cls.SetValue(1, "SURVEY_TYPE_CODE")
   Call cls.SetValue(2, "SURVEY_TYPE_NAME")
   Call cls.SetValue(3, "REMARK")
   Call cls.SetValue(4, "USE_FLAG")
   Call cls.SetValue(5, "CREATE_USER")
   Call cls.SetValue(6, "CREATE_DATETIME")
   Call cls.SetValue(7, "UPDATE_USER")
   Call cls.SetValue(8, "UPDATE_DATETIME")
   count = 0
   cbo.Clear
   For i = 0 To Rowcount - 1
      ReDim Preserve pDataSurvey(count + 1) As OffEqType
      
      pDataSurvey(count).id = cls.GetValue(0)
      pDataSurvey(count).Code = cls.GetValue(1)
      pDataSurvey(count).name = cls.GetValue(2)
      pDataSurvey(count).Remark = cls.GetValue(3)
      pDataSurvey(count).UseFlag = cls.GetValue(4)
      pDataSurvey(count).CreateUser = cls.GetValue(5)
      pDataSurvey(count).CreateDateTime = cls.GetValue(6)
      pDataSurvey(count).UpdateUser = cls.GetValue(7)
      pDataSurvey(count).UpdateDatetime = cls.GetValue(8)
      
      cbo.AddItem pDataSurvey(count).name
      count = count + 1
      
   Next i
   
   If isAll Then
      cbo.AddItem CONST_TEXT_ALL
   End If

If cbo.ListCount > 0 Then
   LoadCboSurveyType = True
End If

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
errHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboSurveyType")
   Err.Raise gErrhandler.LastErrNo, "LoadCboSurveyType", gErrhandler.LastErrMsg
End Function

Private Sub cboProductType_Click()
On Error GoTo errHandle
    
   cboOfType.Clear
   
   If cboProductType.Text = "ครุภัณฑ์สำนักงาน" Then
        Call LoadCboOffEqType(cboOfType, pDataOffEq, True)
        cboOfType.listindex = cboOfType.ListCount - 1
   Else
        Call LoadCboSurveyType(cboOfType, pDataOffEq, True, False)
        cboOfType.listindex = cboOfType.ListCount - 1
   End If
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   Call ClearTextBox
   ctlPrintFile.ClearField
   mLock.UnlockUI
If txtYear.enabled Then txtYear.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo errHandle
    Unload Me
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Index = 1 Then
    ElseIf Index = 0 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddress2, txtDescAdderss2)
   ElseIf Index = 2 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If Not ValidateData Then GoTo BEFORE_EXIT
If Not LoadData Then
   ctlPrintFile.enabled = False
   GoTo BEFORE_EXIT
End If
Call bSetUI(Ready)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim pReportName As String
   Dim pCondition As String
   Dim separateChar As String
   
   'Get Report Name
   If cboProductType.listindex = 1 Then
        pReportName = "ข้อมูลบัญชีครุภัณฑ์สำรวจ  ที่ควรจำหน่าย (จน.5) ประจำปีงบประมาณ " & Trim$(txtYear.Text)
   Else
        pReportName = "ข้อมูลบัญชีครุภัณฑ์สำนักงาน  ที่ควรจำหน่าย (จน.5) ประจำปีงบประมาณ " & Trim$(txtYear.Text)
   End If
   
   separateChar = ", "
   pCondition = pCondition & lblYear.Caption & " " & txtYear.Text & ", " & lblProductType.Caption & " " & cboProductType.Text
   pCondition = pCondition & IIf(Len(cboOfType.Text) > 0, separateChar & "ประเภทครุภัณฑ์ " & cboOfType.Text, "")
   If Len(txtEndCode(0).Text) > 0 Then
      pCondition = pCondition & separateChar & " หมายเลขครุภัณฑ์ : " & txtEndCode(0).Text & IIf(txtEndCode(1).Text <> txtEndCode(0).Text, " ถึง " & txtEndCode(1).Text, "")
   End If
   pCondition = pCondition & IIf(Len(txtOfName.Text) > 0, separateChar & "ชื่อครุภัณฑ์ : " & txtOfName.Text, "")
   
   If Len(Trim$(txtDescAdderss.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & MskAddress.Text & " " & txtDescAdderss.Text
      If Len(Trim$(txtDescAdderss2.Text)) > 0 And (Trim$(MskAddress.Text) <> Trim$(MskAddress2.Text)) Then
         pCondition = pCondition & " ถึง :" & MskAddress2.Text & " " & txtDescAdderss2.Text
      End If
   End If
   
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.ConditionNotBold = True
   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 10
   ctlPrintFile.HeaderFormat = "^5|^3|^4|^4|^4|^4|^2|^3|^3|^3|^3|^3|^3|^3;"
   ctlPrintFile.DataFormat = "<5|<3|<4|<4|<4|<4|>2|>3|>3|^3|^3|<3|^3|<3;"
   ctlPrintFile.AdjustFormat = "|0.95||||0.95|0.95|0.95|0.95||0.95|0.95||"
   ctlPrintFile.MarginLeft = 700
   ctlPrintFile.MarginRight = 700
   ctlPrintFile.GridData = GridEX1
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = pReportName
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = COL.C_COUNT
   Call ctlPrintFile.ReadyPrint
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo errHandle

    If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
    If Not mCArray Is Nothing Then Set mCArray = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo errHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call LoadCboData
   Call bSetUI(Initial)
   Call SetProperty
   Call SetTabIndex
   
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   
   MskAddress.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescAdderss.Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub InitialGrid()
On Error GoTo errHandle
Dim i As Long
Dim j As Long
Dim nRows As Long

Dim colNew As JSColumn

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Call Grid_Init_Default(GridEX1, False, True, True)
m_TotalWidth = 16
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 3, jgexEditNone)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 2, jgexAlignRight)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ จน.5", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.5", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.6", 2, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็นคณะกรรมการ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)

Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(COL.C_COUNT)
Call mCGridEx.InitObject(GridEX1, mCArray, , False)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo errHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         ctlPrintFile.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
      Case Enum_ScrMode.Ready
         ctlPrintFile.enabled = True
         cmdExit.Visible = True: cmdExit.enabled = True
   End Select
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub MskAddress_Change()
On Error GoTo errHandle

txtDescAdderss.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo errHandle

Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress2_Change()
On Error GoTo errHandle

txtDescAdderss2.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress2_GotFocus()
On Error GoTo errHandle

Call SetHighLightMaskEdBox(MskAddress2)

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล จาก", txtDescAdderss) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress2_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress2, "ศูนย์เครื่องจักรกล ถึง", txtDescAdderss2) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, DescAdderss As SmartTextBox)
On Error GoTo errHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gAMPHUR_LEVEL = "Y"
'frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS805
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   DescAdderss.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub


Private Sub ClearGrid()
On Error GoTo errHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   ctlPrintFile.ClearField
   ctlPrintFile.enabled = False

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo errHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
     
   cboOfType.listindex = cboOfType.ListCount - 1
   MskAddress.Text = gConstOrgAddressFormat
   MskAddress2.Text = gConstOrgAddressFormat
Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo errHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim sCode As String
Dim Index As Long
Dim sMsg As String
Dim ErrCode As Long
ValidateData = False


   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
 
 If Not CheckFromTo(txtEndCode(0).Text, txtEndCode(1).Text, Label3.Caption & "(จาก)", Label3.Caption & "(ถึง)") Then
      mLock.UnlockUI
      If txtEndCode(0).enabled And txtEndCode(0).Visible Then txtEndCode(0).SetFocus
      GoTo BEFORE_EXIT
 End If
 
 If txtEndCode(1).Text = "" Then txtEndCode(1).Text = txtEndCode(0).Text
 
    
   If MskAddress.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
      MskAddress.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress, True, lblOrg.Caption & " (จาก)") Then
         mLock.UnlockUI
         If MskAddress.enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress, lblOrg.Caption & " (จาก)", txtDescAdderss) Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
  End If
  
  If MskAddress2.Text = gConstOrgAddressFormat Then MskAddress2.Text = MskAddress.Text
    
  If MskAddress2.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress2.Text, sOrgCode, sOrgSubCode)
      MskAddress2.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress2, True, lblOrg.Caption & " (ถึง)") Then
         mLock.UnlockUI
         If MskAddress2.enabled Then MskAddress2.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress2, lblOrg.Caption & " (ถึง)", txtDescAdderss2) Then
            mLock.UnlockUI
            If MskAddress2.enabled Then MskAddress2.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
  End If
   
   If Not CheckOrgFromTo(MskAddress.Text, MskAddress2.Text, lblOrg.Caption & " (จาก)", lblOrg.Caption & " (ถึง)") Then
      Me.enabled = True
      If MskAddress.enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If

ValidateData = True
BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo errHandle

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
On Error GoTo errHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
DescAdderss.Text = pData(1)
GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo errHandle
LoadData = False
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData(COL.C_COUNT) As String
Dim i As Long
Dim cls As clsPipeData

Dim inItemTypeId As String
Dim inItemNoFr As String
Dim inItemNoTo As String
Dim inAssetName As String
Dim inOrgCodeFr As String
Dim inOrgCodeTo As String
Dim inProductType As String

LoadData = False

If cboProductType.listindex = 1 Then
    inProductType = "S"
Else
    inProductType = "O"
End If


If Not cboOfType.Text = CONST_TEXT_ALL Then
   inItemTypeId = pDataOffEq(cboOfType.listindex).id
   If txtEndCode(0).Text <> "" Then
        inItemNoFr = txtBeginCode(0).Text & "-" & Trim$(txtEndCode(0).Text)
   End If
   
   If txtEndCode(1).Text <> "" Then
        inItemNoTo = txtBeginCode(1).Text & "-" & Trim$(txtEndCode(1).Text)
    End If
    
End If

inAssetName = txtOfName.Text

If MskAddress.Text <> gConstOrgAddressFormat Then
      inOrgCodeFr = Replace$(Trim$(MskAddress.Text), "-", "")
End If
If MskAddress2.Text <> gConstOrgAddressFormat Then
      inOrgCodeTo = Replace$(Trim$(MskAddress2.Text), "-", "")
End If

mCArray.Clear
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "PRODUCT_TYPE", inProductType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ITEM_TYPE_ID", inItemTypeId) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ITEM_NO_FR", inItemNoFr) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ITEM_NO_TO", inItemNoTo) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSaSc, pSASD, "ASSET_NAME", inAssetName) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", inOrgCodeFr) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", inOrgCodeTo) Then GoTo BEFORE_EXIT
If Not modUtil.CallService(gSaSc, "E13_SrhJN5", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
 
 lngRowCount = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
 Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, lngRowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
 Dim temp As String
 
      Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
      Call cls.SetValue(COL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
      Call cls.SetValue(COL.C_TYPE_CODE, "TYPE_CODE")
      Call cls.SetValue(COL.C_TYPE_NAME, "TYPE_NAME")
      Call cls.SetValue(COL.C_ASSET_NAME, "ASSET_NAME")
      Call cls.SetValue(COL.C_ITEM_NO, "ITEM_NO")
      Call cls.SetValue(COL.C_MAKE_NAME, "MAKE_NAME")
      Call cls.SetValue(COL.C_QUANTITY, "QUANTITY")
      Call cls.SetValue(COL.C_UNIT_PRICE, "UNIT_PRICE")
      Call cls.SetValue(COL.C_TOTAL_PRICE, "TOTAL_PRICE")
      Call cls.SetValue(COL.C_JN5_DOC_NO, "JN5_DOC_NO")
      Call cls.SetValue(COL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
      Call cls.SetValue(COL.C_JN6_DOC_DATE, "JN6_DOC_DATE")
      Call cls.SetValue(COL.C_OPINION_REMARK, "OPINION_REMARK")
      Call cls.SetValue(COL.C_JN5_REMARK, "JN5_REMARK")
      
   For i = 0 To lngRowCount - 1

        temp = ""
        temp = cls.GetValue(COL.C_ORG_CODE) & cls.GetValue(COL.C_ORG_SUBCODE)
        pData(GRD.G_ORG_NAME) = Format_OrgAddress(temp, True) & ": " & cls.GetValue(COL.C_ORG_NAME)
        pData(GRD.G_OFF_EQ_TYPE_CODE) = cls.GetValue(COL.C_TYPE_CODE)
        pData(GRD.G_OFF_EQ_TYPE_NAME) = cls.GetValue(COL.C_TYPE_NAME)
        pData(GRD.G_ASSET_OFF_EQ_NAME) = cls.GetValue(COL.C_ASSET_NAME)
        pData(GRD.G_OFF_EQ_NO) = cls.GetValue(COL.C_ITEM_NO)
        pData(GRD.G_OFF_EQ_MAKE_NAME) = cls.GetValue(COL.C_MAKE_NAME)
        pData(GRD.G_QUANTITY) = cls.GetValue(COL.C_QUANTITY)
        pData(GRD.G_UNIT_PRICE) = Format_Number(cls.GetValue(COL.C_UNIT_PRICE))
        pData(GRD.G_TOTAL_PRICE) = Format_Number(cls.GetValue(COL.C_TOTAL_PRICE))
        pData(GRD.G_JN5_DOC_NO) = cls.GetValue(COL.C_JN5_DOC_NO)
        pData(GRD.G_JN5_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_JN5_DOC_DATE))
        pData(GRD.G_JN6_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_JN6_DOC_DATE))
        pData(GRD.G_OPINION_REMARK) = cls.GetValue(COL.C_OPINION_REMARK)
        pData(GRD.G_JN5_REMARK) = cls.GetValue(COL.C_JN5_REMARK)

        mCArray.Add (pData)
   Next i
  
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
errHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub txtOfName_Change()
On Error GoTo errHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOfName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo errHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo errHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetProperty()
On Error GoTo errHandle
txtEndCode(0).maxLength = 16
txtEndCode(1).maxLength = 16
txtOfName.maxLength = 100
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo errHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   cboOfType.TabIndex = Index
   Index = Index + 1
   txtBeginCode(0).TabIndex = Index
   Index = Index + 1
   txtEndCode(0).TabIndex = Index
   Index = Index + 1
   txtBeginCode(1).TabIndex = Index
   Index = Index + 1
   txtEndCode(1).TabIndex = Index
   Index = Index + 1
   txtOfName.TabIndex = Index
   Index = Index + 1
   MskAddress.TabIndex = Index
   Index = Index + 1
   cmdFind(2).TabIndex = Index
   Index = Index + 1
   MskAddress2.TabIndex = Index
   Index = Index + 1
   cmdFind(0).TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   GridEX1.TabIndex = Index
   Index = Index + 1
   ctlPrintFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

