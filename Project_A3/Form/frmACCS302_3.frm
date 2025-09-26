VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS302_3 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   " ข้อมูลการขอถอนคืนเงิน [ACCS302_3]"
   ClientHeight    =   6525
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10035
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6525
   ScaleWidth      =   10035
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6460
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   10000
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   135
         TabIndex        =   14
         Top             =   6000
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8500
         TabIndex        =   15
         Top             =   6000
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3375
         Left            =   135
         TabIndex        =   13
         Top             =   2540
         Width           =   9700
         _ExtentX        =   17119
         _ExtentY        =   5953
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS302_3.frx":0000
         FormatStyle(2)  =   "frmACCS302_3.frx":00E0
         FormatStyle(3)  =   "frmACCS302_3.frx":023C
         FormatStyle(4)  =   "frmACCS302_3.frx":02EC
         FormatStyle(5)  =   "frmACCS302_3.frx":03A0
         FormatStyle(6)  =   "frmACCS302_3.frx":0478
         FormatStyle(7)  =   "frmACCS302_3.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS302_3.frx":0550
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2300
         Left            =   150
         TabIndex        =   17
         Top             =   90
         Width           =   9700
         Begin EMS.SmartTextBox txtRevType 
            Height          =   315
            Left            =   3270
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   740
            Width           =   4365
            _ExtentX        =   7699
            _ExtentY        =   556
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
         Begin VB.CommandButton cmdRevType 
            Caption         =   "..."
            Height          =   320
            Left            =   2835
            TabIndex        =   3
            Top             =   720
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRevCode 
            Height          =   315
            Left            =   2070
            TabIndex        =   2
            Top             =   720
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   3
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2070
            TabIndex        =   4
            Top             =   1110
            Width           =   3840
            _ExtentX        =   6773
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtAmtTo 
            Height          =   315
            Left            =   4860
            TabIndex        =   10
            Top             =   1830
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtAmtFrom 
            Height          =   315
            Left            =   2070
            TabIndex        =   9
            Top             =   1830
            Width           =   2100
            _ExtentX        =   3704
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   2835
            TabIndex        =   1
            Top             =   360
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   8100
            TabIndex        =   11
            Top             =   390
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   8100
            TabIndex        =   12
            Top             =   840
            Width           =   1335
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   3210
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   1470
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5535
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1470
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   2070
            TabIndex        =   5
            Top             =   1470
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   4410
            TabIndex        =   7
            Top             =   1470
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Left            =   3270
            TabIndex        =   0
            TabStop         =   0   'False
            Top             =   360
            Width           =   4350
            _ExtentX        =   7673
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
         Begin MSMask.MaskEdBox mskDivision_Code 
            Height          =   315
            Left            =   2070
            TabIndex        =   22
            Top             =   360
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Enabled         =   0   'False
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDocNoFrom 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เอกสารขอคืนเงินเลขที่"
            Height          =   225
            Left            =   420
            TabIndex        =   25
            Top             =   1140
            Width           =   1635
         End
         Begin VB.Label lblAmtTo 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   255
            Left            =   4530
            TabIndex        =   24
            Top             =   1890
            Width           =   255
         End
         Begin VB.Label lblAmtFrom 
            BackColor       =   &H00FFFFFF&
            Caption         =   "  จำนวนเงิน"
            Height          =   225
            Left            =   1080
            TabIndex        =   23
            Top             =   1860
            Width           =   855
         End
         Begin VB.Label lblMoneyType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเงินที่ขอถอนคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   21
            Top             =   765
            Width           =   1650
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานที่ขอถอนคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   20
            Top             =   390
            Width           =   1515
         End
         Begin VB.Label lblStartDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เอกสารวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1095
            TabIndex        =   19
            Top             =   1530
            Width           =   840
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            Height          =   195
            Left            =   3840
            TabIndex        =   18
            Top             =   1530
            Width           =   495
         End
      End
   End
End
Attribute VB_Name = "frmACCS302_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS302_3"
Private Const SCREEN_ID = "ACCS302_3"
Private Const TITLE_NAME = "ข้อมูลการขอถอนคืนเงิน"

Private Const CONST_REQ_REF_OPTION = 3
Private mClsOrg As clsOrg

Private Enum DocumentDate
   STARTDATE = 0
   endDate = 1
End Enum

Private Enum COL
   DOC_DATE = 0
   doc_no
   REVENUE_TYPE_NAME
   REQ_NAME
   REQ_AMT
   REF_ID
   REF_TYPE
   VL_ID
   DEBIT_REQ_TYPE
   count
End Enum

Private Enum GridCol
   COL1 = 0
   COL2
   col3
   col4
   count
End Enum

Private mREQ_REF As String
Private mORG_ID As String
Private mDOC_NO As String
Private mFROM_DOC_DATE As String
Private mTO_DOC_DATE As String
Private mType_id As String
Private mSUPPLIER_ID As String
Private mREQ_NAME As String
Private mFROM_DOC_AMT As String
Private mTO_DOC_AMT As String
Private mREVENUE_TYPE_ID As String

Private out_VL_ID() As String
Private out_REF_TYPE() As Integer
Private out_REF_ID() As String
Private out_doc_date() As String
Private out_Doc_no() As String
Private out_REQ_NAME() As String
Private out_REQ_AMT() As String
Private out_DEBIT_REQ_TYPE() As String

Private sCode As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As clsLockUI
Private bFromLoad As Boolean
Private InputDate As String
Private docNo As String
Private RefId As String
Private RefType As Integer
Private VlId As String
Private mDebitReqType As String
Private m_CANCEL As Boolean

Public Property Get gDocDate() As String
   gDocDate = InputDate
End Property
Public Property Get gVlId() As String
   gVlId = VlId
End Property
Public Property Get gRefId() As String
   gRefId = RefId
End Property
Public Property Get gDocNo() As String
   gDocNo = docNo
End Property
Public Property Get gRefType() As Integer
   gRefType = RefType
End Property
Public Property Get gDebitReqType() As String
   gDebitReqType = mDebitReqType
End Property
Public Property Get SelectCancel() As Boolean
      SelectCancel = m_CANCEL
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   LoadData = False
   If mCArray.ItemCount > 0 Then: mCArray.Clear

   'Validate
   If Not ValidateData Then GoTo BEFORE_EXIT
   'get data
   
   mREQ_REF = CONST_REQ_REF_OPTION
   mDOC_NO = txtDocNo.Text
   mFROM_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
   mTO_DOC_DATE = DateDMY2YMD(mskDate(1).Text)
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REQ_REF", mREQ_REF) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mDOC_NO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", mFROM_DOC_DATE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", mTO_DOC_DATE) Then GoTo BEFORE_EXIT
   If UnFormat_Number(txtAmtFrom.Text) <> "0.00" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_AMT", UnFormat_Number(txtAmtFrom.Text)) Then: GoTo BEFORE_EXIT
   End If
   If UnFormat_Number(txtAmtTo.Text) <> "0.00" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_AMT", UnFormat_Number(txtAmtTo.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mREVENUE_TYPE_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "VL_DOC_STATUS", "N") Then: GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_LstForRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
      
   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
  
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.count - 1) As String
   ReDim out_doc_date(0 To rowCount - 1) As String
   ReDim out_REF_ID(0 To rowCount - 1) As String
   ReDim out_Doc_no(0 To rowCount - 1) As String
   ReDim out_REF_TYPE(0 To rowCount - 1) As Integer
   ReDim out_VL_ID(0 To rowCount - 1) As String
   ReDim out_REQ_NAME(0 To rowCount - 1) As String
   ReDim out_REQ_AMT(0 To rowCount - 1) As String
   ReDim out_DEBIT_REQ_TYPE(0 To rowCount - 1) As String
   
   Call cls.SetValue(COL.VL_ID, "VL_ID")
   Call cls.SetValue(COL.REF_TYPE, "REF_TYPE")
   Call cls.SetValue(COL.REF_ID, "REF_ID")
   Call cls.SetValue(COL.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COL.REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
   Call cls.SetValue(COL.DEBIT_REQ_TYPE, "DEBIT_REQ_TYPE")

   For i = 0 To rowCount - 1
      out_doc_date(i) = cls.GetValue(COL.DOC_DATE)
      out_VL_ID(i) = cls.GetValue(COL.VL_ID)
      out_REF_ID(i) = cls.GetValue(COL.REF_ID)
      out_Doc_no(i) = cls.GetValue(COL.doc_no)
      out_REF_TYPE(i) = cls.GetValue(COL.REF_TYPE)
      out_REQ_NAME(i) = cls.GetValue(COL.REQ_NAME)
      out_REQ_AMT(i) = cls.GetValue(COL.REQ_AMT)
      out_DEBIT_REQ_TYPE(i) = cls.GetValue(COL.DEBIT_REQ_TYPE)

      pData(COL.VL_ID) = out_VL_ID(i)
      pData(COL.REF_ID) = out_REF_ID(i)
      pData(COL.DOC_DATE) = ThaiDate(out_doc_date(i))
      pData(COL.doc_no) = out_Doc_no(i)
      pData(COL.REF_TYPE) = out_REF_TYPE(i)
      pData(COL.REQ_NAME) = out_REQ_NAME(i)
      pData(COL.REQ_AMT) = Format_Number(out_REQ_AMT(i))
      pData(COL.REVENUE_TYPE_NAME) = cls.GetValue(COL.REVENUE_TYPE_NAME)
      pData(COL.DEBIT_REQ_TYPE) = out_DEBIT_REQ_TYPE(i)
      mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารขอถอนคืนเงิน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเงินที่ขอถอนคืน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายให้", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   
      
   m_TotalWidth = 19
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   grdData.Columns(1).Width = 1140
   grdData.Columns(2).Width = 2070
   grdData.Columns(3).Width = 2460
   grdData.Columns(4).Width = 2335
   grdData.Columns(5).Width = 1095

   Call mCArray.Init(COL.count)
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgName As String
   ValidateData = False
   sCode = ""
   Set mClsOrg = New clsOrg
   If Trim$(mskDivision_Code.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDivision.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDivision_Code.Visible And mskDivision_Code.Enabled Then mskDivision_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Trim$(mskDivision_Code.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskDivision_Code) Then
         txtDivision_Name.Text = mClsOrg.ORG_NAME
         mskDivision_Code.Text = mClsOrg.ORG_FULLCODE
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtRevCode.Text, lblMoneyType.Caption, 1, 3, False, False) Then
      mLock.UnlockUI
      If txtRevCode.Enabled And txtRevCode.Visible Then
         txtRevCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Len(txtRevCode.Text) <> 0 Then
      If Len(mREVENUE_TYPE_ID) = 0 Then
         If Not ListRevenueType Then
            mLock.UnlockUI
            If txtRevCode.Enabled And txtRevCode.Visible Then
               txtRevCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Len(Trim$(txtDocNo.Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "เอกสารวันที่") Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(1), False, , "ถึงวันที่") Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "เอกสารวันที่", "ถึงวันที่") Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then: mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtAmtFrom.Text)) > 16 Then
      Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmtFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtAmtTo.Text)) > 16 Then
      Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmtTo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not CheckFromTo(txtAmtFrom.Text, txtAmtTo.Text, "จำนวนเงินจาก", "จำนวนเงินถึง") Then
      mLock.UnlockUI
      txtAmtFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub ClearData()

   If Not mREQ_REF = "" Then mREQ_REF = ""
   If Not mDOC_NO = "" Then mDOC_NO = ""
   If Not mFROM_DOC_DATE = "" Then mFROM_DOC_DATE = ""
   If Not mTO_DOC_DATE = "" Then mTO_DOC_DATE = ""
   If Not mSUPPLIER_ID = "" Then mSUPPLIER_ID = ""
   If Not mREQ_NAME = "" Then mREQ_NAME = ""
   If Not mFROM_DOC_AMT = "" Then mFROM_DOC_AMT = ""
   If Not mTO_DOC_AMT = "" Then mTO_DOC_AMT = ""

End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   
   
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.name <> "txtDivision_Name" Then
          obj.Text = ""
       End If
       If (TypeOf obj Is MaskEdBox) And obj.name <> "mskDivision_Code" Then
          obj.Text = ClearMskEd(obj)
       End If
   Next obj
   
   Call ClearGrid
   cmdSelect.Enabled = False
   Call ClearData


BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdRevType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmRevenueType As frmACCS331
   
   Set frmRevenueType = New frmACCS331
   frmRevenueType.Show vbModal
   
   If Not frmRevenueType.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtRevCode.Text = frmRevenueType.P_REVENUE_TYPE_CODE
   txtRevType.Text = frmRevenueType.P_REVENUE_TYPE_NAME
   mREVENUE_TYPE_ID = frmRevenueType.P_REVENUE_TYPE_ID

BEFORE_EXIT:
   If Not frmRevenueType Is Nothing Then Unload frmRevenueType: Set frmRevenueType = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRevType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   mORG_ID = gUser.ORG_ID
   Call initGrid

   Call CenterForm(Me)
   cmdDivision.Enabled = False
   cmdSelect.Enabled = False
   
   cmdDate(DocumentDate.STARTDATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(DocumentDate.endDate).Picture = LoadResPicture("CALENDAR", 0)
   
   mskDivision_Code.Text = Format_Org(gUser.ORG_FULLCODE)
   txtDivision_Name.Text = gUser.ORG_NAME
   
   m_CANCEL = True
   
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount > 0 Then
      InputDate = out_doc_date(grdData.Row - 1)
      docNo = out_Doc_no(grdData.Row - 1)
      RefId = out_REF_ID(grdData.Row - 1)
      RefType = out_REF_TYPE(grdData.Row - 1)
      VlId = out_VL_ID(grdData.Row - 1)
      mDebitReqType = out_DEBIT_REQ_TYPE(grdData.Row - 1)
      m_CANCEL = False
      Call DoExit
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDate_Change(Index As Integer)
   Call ClearGrid
End Sub

Private Sub mskDivision_Code_KeyDown(KeyCode As Integer, Shift As Integer)
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   Set clsOrg = New clsOrg
   
   If KeyCode = 13 Then
      If mskDivision_Code.Text = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Org(mskDivision_Code, , lblDivision.Caption) Then mLock.UnlockUI: mskDivision_Code.SetFocus: GoTo BEFORE_EXIT
      If Not GetOrg_Acc(clsOrg, mskDivision_Code) Then Call ClearData: GoTo BEFORE_EXIT
      mskDivision_Code.Text = clsOrg.ORG_FULLCODE
      txtDivision_Name.Text = clsOrg.ORG_NAME
      
   Else
   
   Call ClearGrid
   txtDivision_Name.Text = ""
         
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDivision_Code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'==================================== Button ====================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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
Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      docNo = out_Doc_no(grdData.Row - 1)
      RefId = out_REF_ID(grdData.Row - 1)
      RefType = out_REF_TYPE(grdData.Row - 1)
      VlId = out_VL_ID(grdData.Row - 1)
      mDebitReqType = out_DEBIT_REQ_TYPE(grdData.Row - 1)
      m_CANCEL = False
      Call DoExit
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   m_CANCEL = True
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LoadData Then
      cmdSelect.Enabled = False
      Call ClearData
   Else
      cmdSelect.Enabled = True
      Call ClearData
   End If

BEFORE_EXIT:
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
      
      If mCArray.ItemCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      cmdSelect.Enabled = False
End Sub

Private Sub txtAmtFrom_Change()
   Call ClearGrid
End Sub

Private Sub txtAmtTo_Change()
   Call ClearGrid
End Sub

Private Sub txtDocNo_Change()
   Call ClearGrid
End Sub



Private Sub txtRevType_Change()
   Call ClearGrid
End Sub

Private Sub txtRevCode_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   txtRevType.Text = ""
   mREVENUE_TYPE_ID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRevCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRevCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRevCode.Text, lblMoneyType.Caption, 1, 3, True, False) Then
      mLock.UnlockUI
      If txtRevCode.Enabled And txtRevCode.Visible Then
         txtRevCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ListRevenueType Then
      mLock.UnlockUI
      If txtRevCode.Enabled And txtRevCode.Visible Then
         txtRevCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRevCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ListRevenueType() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strRevenueTypeCode As String
   
   ListRevenueType = False
   
   strServiceName = "A3_LstRevenueType"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strRevenueTypeCode = txtRevCode.Text
      
    If Not SASDAddVar(gSaSc, lngSin, "REVENUE_TYPE_CODE", strRevenueTypeCode) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, "ประเภทเงินที่ถอนคืน") Then
      GoTo BEFORE_EXIT
   End If

   txtRevType.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REVENUE_TYPE_NAME"))
   mREVENUE_TYPE_ID = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REVENUE_TYPE_ID"))
   
   ListRevenueType = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRevenueType")
   Err.Raise gErrhandler.LastErrNo, "ListRevenueType", gErrhandler.LastErrMsg
End Function
