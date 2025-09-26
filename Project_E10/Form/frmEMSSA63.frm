VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA63 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7200
   ClientLeft      =   165
   ClientTop       =   2700
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7200
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin EMS.uEMSPrintSearch ctlPrintSearch 
      Height          =   495
      Left            =   60
      TabIndex        =   32
      Top             =   6510
      Width           =   8025
      _ExtentX        =   14155
      _ExtentY        =   873
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   5
      Top             =   6510
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6465
      Left            =   60
      TabIndex        =   7
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2175
         Left            =   90
         TabIndex        =   8
         Top             =   150
         Width           =   11490
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   2040
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   1740
            Width           =   2055
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Left            =   2040
            TabIndex        =   26
            Top             =   1020
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   6030
            Style           =   1  'Graphical
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   8070
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   2040
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   660
            Width           =   2055
         End
         Begin VB.CommandButton cmdFindOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6720
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   300
            Width           =   315
         End
         Begin VB.CommandButton cmdFindOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2820
            Style           =   1  'Graphical
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   300
            Width           =   330
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   2
            Top             =   300
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   3
            Top             =   720
            Width           =   1335
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   3210
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   300
            Width           =   2385
            _ExtentX        =   4207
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   0
            Left            =   2040
            TabIndex        =   0
            Top             =   300
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Index           =   1
            Left            =   5940
            TabIndex        =   13
            Top             =   300
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7110
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   300
            Width           =   2385
            _ExtentX        =   4207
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4830
            TabIndex        =   20
            Top             =   1020
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   6870
            TabIndex        =   21
            Top             =   1020
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF101No 
            Height          =   315
            Left            =   2040
            TabIndex        =   29
            Top             =   1380
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtF128No 
            Height          =   315
            Left            =   4830
            TabIndex        =   30
            Top             =   1380
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblDocStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะของเอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   31
            Top             =   1800
            Width           =   1245
         End
         Begin VB.Label lblF128No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3855
            TabIndex        =   28
            Top             =   1440
            Width           =   870
         End
         Begin VB.Label lblF101No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1020
            TabIndex        =   27
            Top             =   1440
            Width           =   855
         End
         Begin VB.Label lblReqNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบเบิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1110
            TabIndex        =   24
            Top             =   1080
            Width           =   840
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   4380
            TabIndex        =   23
            Top             =   1080
            Width           =   315
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   6585
            TabIndex        =   22
            Top             =   1080
            Width           =   180
         End
         Begin VB.Label lblReqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการเบิก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   795
            TabIndex        =   16
            Top             =   720
            Width           =   1110
         End
         Begin VB.Label lblOrgCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   5700
            TabIndex        =   15
            Top             =   360
            Width           =   180
         End
         Begin VB.Label lblOrgCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   360
            TabIndex        =   11
            Top             =   360
            Width           =   1575
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3975
         Left            =   90
         TabIndex        =   4
         Top             =   2400
         Width           =   11490
         _ExtentX        =   20267
         _ExtentY        =   7011
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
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
         FormatStyle(1)  =   "frmEMSSA63.frx":0000
         FormatStyle(2)  =   "frmEMSSA63.frx":015C
         FormatStyle(3)  =   "frmEMSSA63.frx":020C
         FormatStyle(4)  =   "frmEMSSA63.frx":02C0
         FormatStyle(5)  =   "frmEMSSA63.frx":0398
         FormatStyle(6)  =   "frmEMSSA63.frx":0450
         FormatStyle(7)  =   "frmEMSSA63.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSA63.frx":0550
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSA63"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSA63"
Private Const TITLE_NAME = "สืบค้นการตรวจสอบและติดตามสถานะ การจัดซื้อวัสดุสำนักงาน"
Private Const SCREEN_ID = "EMSSA63"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mcArray As CgrdArray

Private iMode As Enum_ScrMode
Public Event UnloadForm()

Private Enum GCOL
   C_ORG_NAME = 0
   C_F102_NO
   C_F102_DATE
   C_FLAG_REQ_DESC
   C_F101_NO
   C_F101_DATE
   C_F122_NO
   C_F122_DATE
   C_F128_NO
   C_F128_DATE
   C_F128_1_NO
   C_F128_1_DATE
   C_CONSIGNEE_DATE
   C_PAY_DATE
   C_TOTAL_PRICE

   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_F102_ID

   C_COUNT
End Enum

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
   
   Set mcArray = New CgrdArray
   Set mCGridEx = New CGridEX

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำใบเบิก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทใบเบิก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ " & vbCrLf & "พ.1-01", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ " & vbCrLf & "พ.1-01", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ " & vbCrLf & "พ.1-22", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ " & vbCrLf & "พ.1-22", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ " & vbCrLf & "พ.1-28", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ " & vbCrLf & "พ.1-28", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ " & vbCrLf & "พ. 1-28/1", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ " & vbCrLf & "พ.1-28/1", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mcArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mcArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(mskOrgCode(0), i)
   Call SetCtrlProperty(cmdFindOrg(0), i)
   Call SetSmartTextBoxProperty(txtOrgName(0), i, True)

   Call SetCtrlProperty(mskOrgCode(1), i)
   Call SetCtrlProperty(cmdFindOrg(1), i)
   Call SetSmartTextBoxProperty(txtOrgName(1), i, True)

   Call SetCtrlProperty(cboType, i)
   Call SetSmartTextBoxProperty(txtReqNo, i, , , gMaxLengthDocNo)
   
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   
   Call SetSmartTextBoxProperty(txtF101No, i, , , gMaxLengthDocNo)
   Call SetSmartTextBoxProperty(txtF128No, i, , , gMaxLengthDocNo)
   
   Call SetCtrlProperty(cboStatus, i)

   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)

   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(ctlPrintSearch, i)

   Call SetCtrlProperty(cmdExit, i)
   
   cboType.Clear
   cboType.AddItem "ทั้งหมด"
   cboType.AddItem "ซื้อมาจ่ายไป"
   cboType.AddItem "เข้าคลังพัสดุ"
   cboType.listindex = 0
   
   cboStatus.Clear
   cboStatus.AddItem "จัดทำ พ.1-01 แล้ว"
   cboStatus.AddItem "จัดทำ พ.1-28 แล้ว"
   cboStatus.AddItem "จัดทำ พ.1-28/1 แล้ว"
   cboStatus.AddItem "ตรวจรับแล้ว"
   cboStatus.listindex = 0
   
   ctlPrintSearch.SCREEN_NO = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         ctlPrintSearch.Enabled = False
      Case Ready
         grdData.Enabled = True
         ctlPrintSearch.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim cls As clsPipeData

Dim sFlagRequest As String
Dim sPurchaseStatus As String

LoadData = False

   sServiceName = "E10_SrhPurchaseStatus"
   sFlagRequest = IIf(cboType.listindex = 0, "A", cboType.listindex)
   sPurchaseStatus = cboStatus.listindex + 1
   
   mcArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", Unformat_Org(mskOrgCode(0).Text)) Then GoTo BEFORE_EXIT
   
   If Not mskOrgCode(1).Text = gConstOrgAddressFormat Then
      If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", Unformat_Org(mskOrgCode(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not sFlagRequest = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "FLAG_REQUEST", sFlagRequest) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtReqNo.Text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "F102_NO", txtReqNo.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Not mskDate(0).Text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "F102_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not mskDate(1).Text = gConstMskDate Then
      If Not SASDAddVar(gSaSc, lngSin, "F102_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtF101No.Text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "F101_NO", txtF101No.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(txtF128No.Text) = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "F128_NO", txtF128No.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Not sPurchaseStatus = "" Then
      If Not SASDAddVar(gSaSc, lngSin, "PURCHASE_STATUS", sPurchaseStatus) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      
      Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)

      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_F102_NO, "F102_NO")
      Call .SetValue(GCOL.C_F102_DATE, "F102_DATE")
      Call .SetValue(GCOL.C_FLAG_REQ_DESC, "FLAG_REQ_DESC")
      Call .SetValue(GCOL.C_F101_NO, "F101_NO")
      Call .SetValue(GCOL.C_F101_DATE, "F101_DATE")
      Call .SetValue(GCOL.C_F122_NO, "F122_NO")
      Call .SetValue(GCOL.C_F122_DATE, "F122_DATE")
      Call .SetValue(GCOL.C_F128_NO, "F128_NO")
      Call .SetValue(GCOL.C_F128_DATE, "F128_DATE")
      Call .SetValue(GCOL.C_F128_1_NO, "F128_1_NO")
      Call .SetValue(GCOL.C_F128_1_DATE, "F128_1_DATE")
      Call .SetValue(GCOL.C_CONSIGNEE_DATE, "CONSIGNEE_DATE")
      Call .SetValue(GCOL.C_PAY_DATE, "PAY_DATE")
      Call .SetValue(GCOL.C_TOTAL_PRICE, "TOTAL_PRICE")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(GCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(GCOL.C_F102_ID, "F102_ID")

      For i = 0 To RowCount - 1
      
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_F102_NO) = .GetValue(GCOL.C_F102_NO)
         pData(GCOL.C_FLAG_REQ_DESC) = .GetValue(GCOL.C_FLAG_REQ_DESC)
         
         pData(GCOL.C_F101_NO) = .GetValue(GCOL.C_F101_NO)
         pData(GCOL.C_F122_NO) = .GetValue(GCOL.C_F122_NO)
         pData(GCOL.C_F128_NO) = .GetValue(GCOL.C_F128_NO)
         pData(GCOL.C_F128_1_NO) = .GetValue(GCOL.C_F128_1_NO)
         
         pData(GCOL.C_F102_DATE) = ThaiDate(.GetValue(GCOL.C_F102_DATE))
         pData(GCOL.C_F101_DATE) = ThaiDate(.GetValue(GCOL.C_F101_DATE))
         pData(GCOL.C_F122_DATE) = ThaiDate(.GetValue(GCOL.C_F122_DATE))
         pData(GCOL.C_F128_DATE) = ThaiDate(.GetValue(GCOL.C_F128_DATE))
         pData(GCOL.C_F128_1_DATE) = ThaiDate(.GetValue(GCOL.C_F128_1_DATE))
         pData(GCOL.C_CONSIGNEE_DATE) = ThaiDate(.GetValue(GCOL.C_CONSIGNEE_DATE))
         pData(GCOL.C_PAY_DATE) = ThaiDate(.GetValue(GCOL.C_PAY_DATE))
         
         pData(GCOL.C_TOTAL_PRICE) = Format_Number(.GetValue(GCOL.C_TOTAL_PRICE))
         
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         pData(GCOL.C_ORG_CODE) = .GetValue(GCOL.C_ORG_CODE)
         pData(GCOL.C_ORG_SUBCODE) = .GetValue(GCOL.C_ORG_SUBCODE)
         pData(GCOL.C_F102_ID) = .GetValue(GCOL.C_F102_ID)

         mcArray.Add pData
         
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   Set cls = Nothing

LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType
ValidateData = False

   If Not AccValidate_Org_FromTo_Ex(mskOrgCode(0), txtOrgName(0), _
                                    mskOrgCode(1), txtOrgName(1), _
                                    "ศูนย์เครื่องจักรกล (จาก)", "ศูนย์เครื่องจักรกกล (ถึง)", _
                                    True, False, WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskOrgCode(0).Visible And mskOrgCode(0).Enabled Then
               mskOrgCode(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskOrgCode(1).Visible And mskOrgCode(1).Enabled Then
               mskOrgCode(1).SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If
   
   If Not AccValidate_Date(mskDate(0).Text, lblDate(0).Caption, False, True, True) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), _
                                     lblDate(0).Caption, lblDate(1).Caption, _
                                     False, False, False, WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate(0).Visible And mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate(1).Visible And mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearScreen()
On Error GoTo ErrHandle

   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.Org_Name
   
   mskOrgCode(1).Text = gConstOrgAddressFormat
   txtOrgName(1).Text = ""
   
   cboType.listindex = 0
   
   txtReqNo.Text = ""
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   txtF101No.Text = ""
   txtF128No.Text = ""
   
   cboStatus.listindex = 0
   
   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Sub ClearResult()
On Error GoTo ErrHandle

   If mcArray.ItemCount > 0 Then
      mcArray.Clear
      mCGridEx.Rebind
   End If
   
   Call ctlPrintSearch.ClearField
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

'------ BUTTON

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(index))
   If mskDate(index).Visible And mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not OnCmdOrgClick(mskOrgCode(index), txtOrgName(index)) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   ClearScreen

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iMode = Initial
   Call SetLocalMode(iMode)
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)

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

Private Sub ctlPrintSearch_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
Dim pCondition As String
Dim separateChar As String

   pCondition = ""
   separateChar = ""
   
   If Not mskOrgCode(0).Text = gConstOrgAddressFormat Then
      pCondition = pCondition & separateChar & lblOrgCode(0).Caption & " " & mskOrgCode(0).Text & " : " & txtOrgName(0).Text
      If Not mskOrgCode(1).Text = gConstOrgAddressFormat Then
         pCondition = pCondition & separateChar & " " & lblOrgCode(1).Caption & " " & mskOrgCode(1).Text & " : " & txtOrgName(1).Text
      End If
      separateChar = ", "
   End If
   
   pCondition = pCondition & separateChar & " " & lblReqType.Caption & " : " & cboType.Text
   separateChar = ", "
   
   If Not Trim$(txtReqNo.Text) = "" Then
      pCondition = pCondition & separateChar & lblReqNo.Caption & " : " & txtReqNo.Text
      separateChar = ", "
   End If
   
   If Not mskDate(0).Text = gConstMskDate Then
      pCondition = pCondition & separateChar & lblDate(0).Caption & " : " & mskDate(0).Text
      If Not mskDate(1).Text = "" Then
         separateChar = " "
         pCondition = pCondition & separateChar & lblDate(1).Caption & " : " & mskDate(1).Text
      End If
      separateChar = ", "
   End If
   
   If Not Trim$(txtF101No.Text) = "" Then
      pCondition = pCondition & separateChar & lblF101No.Caption & " : " & txtF101No.Text
      separateChar = ", "
   End If
  
   If Not Trim$(txtF128No.Text) = "" Then
      pCondition = pCondition & separateChar & lblF128No.Caption & " : " & txtF128No.Text
      separateChar = ", "
   End If
  
   pCondition = pCondition & separateChar & " " & lblDocStatus.Caption & " : " & cboStatus.Text

   ctlPrintSearch.ReportCondition = pCondition
   ctlPrintSearch.ConditionNotBold = True
   
   ctlPrintSearch.UseDefault = False
   ctlPrintSearch.AdjustFormat = "|0.90||0.90|0.90||0.90||0.90||||||0.90"
   'ctlPrintSearch.HeaderFormat = "^120|^85|^65|^65|^85|^65|^85|^65|^90|^65|^60|^65|^65|^65|^60;"
   'ctlPrintSearch.DataFormat = "  <120|<85|^65|<65|<85|^65|<85|^65|<90|^65|^60|^65|>65|^65|>60;"
   ctlPrintSearch.FontSize = 10
   ctlPrintSearch.MarginLeft = 700
   ctlPrintSearch.MarginRight = 700
   ctlPrintSearch.GridData = grdData
   ctlPrintSearch.DGrd = mCGridEx
   ctlPrintSearch.GridArr = mcArray
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   ctlPrintSearch.PrintColumn = GCOL.C_COUNT
   Call ctlPrintSearch.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintSearch_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------- FORM_EVENT --------------------------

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
   mLock.init Me
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.Org_Name
   
   If Not gUser.Org_Center = "Y" Then
'      mskOrgCode(1).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
'      txtOrgName(1).Text = gUser.Org_Name
      
'      mskOrgCode(0).Enabled = False
'      mskOrgCode(1).Enabled = False
'
'      cmdFindOrg(0).Enabled = False
'      cmdFindOrg(1).Enabled = False
   End If
   
   iMode = Initial
   Call SetLocalMode(iMode)
   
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

   Set mcArray = Nothing
   Set mCGridEx = Nothing

   Set mLock = Nothing
   Set frmEMSSA61 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

'------- CONTROL EVENT

Private Sub cboStatus_Change()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(index As Integer)
On Error GoTo ErrHandle

   mskOrgCode(index).tag = ""
   txtOrgName(index).tag = ""
   
   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim sCOrg As clsOrg
Set sCOrg = New clsOrg

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(sCOrg, mskOrgCode(index)) Then
      If mskOrgCode(index).Visible And mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
   End If
   
   txtOrgName(index).Text = sCOrg.Org_Name
   
BEFORE_EXIT:
   Set sCOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set sCOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Change()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101No_Change()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF128No_Change()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle

   ClearResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
