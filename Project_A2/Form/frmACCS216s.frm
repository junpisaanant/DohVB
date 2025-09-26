VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS216s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   " ข้อมูลการขอถอนคืนเงิน [ACCS238]"
   ClientHeight    =   6420
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10035
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10035
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8740
      TabIndex        =   25
      Top             =   6030
      Width           =   1200
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   24
      Top             =   6030
      Width           =   1200
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6015
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10000
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2115
         Left            =   60
         TabIndex        =   1
         Top             =   60
         Width           =   9915
         Begin VB.ComboBox cboApprFlag 
            Height          =   315
            Left            =   8535
            Style           =   2  'Dropdown List
            TabIndex        =   34
            Top             =   1710
            Width           =   1120
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   8205
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1365
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   6360
            Style           =   1  'Graphical
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   1365
            Width           =   375
         End
         Begin VB.CommandButton cmdDocType 
            Caption         =   "..."
            Height          =   320
            Left            =   8205
            TabIndex        =   21
            Top             =   627
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2610
            TabIndex        =   18
            Top             =   265
            Width           =   375
         End
         Begin VB.ComboBox cboStepFlag 
            Height          =   315
            Left            =   5235
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   1710
            Width           =   1980
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   8700
            TabIndex        =   5
            Top             =   205
            Width           =   1100
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   8700
            TabIndex        =   4
            Top             =   630
            Width           =   1100
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6360
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   997
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8205
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   997
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1905
            TabIndex        =   6
            Top             =   1710
            Width           =   2160
            _ExtentX        =   3810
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
         Begin EMS.SmartTextBox txtWDDocNo 
            Height          =   315
            Left            =   1905
            TabIndex        =   7
            Top             =   1350
            Width           =   2160
            _ExtentX        =   3810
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   5235
            TabIndex        =   8
            Top             =   990
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   7080
            TabIndex        =   9
            Top             =   990
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3015
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   270
            Width           =   4290
            _ExtentX        =   7567
            _ExtentY        =   556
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
            Left            =   1905
            TabIndex        =   20
            Top             =   285
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocTypeName 
            Height          =   315
            Left            =   5235
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   630
            Width           =   2940
            _ExtentX        =   5186
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1905
            TabIndex        =   26
            Top             =   630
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   5235
            TabIndex        =   30
            Top             =   1350
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   7080
            TabIndex        =   31
            Top             =   1350
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRefBudgetYear 
            Height          =   315
            Left            =   1905
            TabIndex        =   36
            Top             =   990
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
         Begin VB.Label lblRefBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณต้นเรื่อง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   37
            Top             =   1050
            Width           =   1425
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะการอนุมัติ"
            Height          =   195
            Left            =   7335
            TabIndex        =   35
            Top             =   1770
            Width           =   1155
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   6810
            TabIndex        =   33
            Top             =   1410
            Width           =   180
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4380
            TabIndex        =   32
            Top             =   1410
            Width           =   795
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่ขอถอนคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   27
            Top             =   690
            Width           =   1695
         End
         Begin VB.Label lblMoneyType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับที่ขอถอนคืน"
            ForeColor       =   &H00400000&
            Height          =   195
            Left            =   3330
            TabIndex        =   23
            Top             =   690
            Width           =   1845
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ขั้นตอน"
            Height          =   195
            Left            =   4650
            TabIndex        =   15
            Top             =   1770
            Width           =   525
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานที่ขอถอนคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   14
            Top             =   330
            Width           =   1515
         End
         Begin VB.Label lblDoc_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เอกสารเลขที่"
            Height          =   195
            Left            =   960
            TabIndex        =   13
            Top             =   1410
            Width           =   885
         End
         Begin VB.Label lblBookRef_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือ"
            Height          =   195
            Left            =   1005
            TabIndex        =   12
            Top             =   1770
            Width           =   840
         End
         Begin VB.Label lblStartDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4485
            TabIndex        =   11
            Top             =   1050
            Width           =   690
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   6810
            TabIndex        =   10
            Top             =   1050
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3744
         Left            =   45
         TabIndex        =   16
         Top             =   2190
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   6615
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
         FormatStyle(1)  =   "frmACCS216s.frx":0000
         FormatStyle(2)  =   "frmACCS216s.frx":00E0
         FormatStyle(3)  =   "frmACCS216s.frx":023C
         FormatStyle(4)  =   "frmACCS216s.frx":02EC
         FormatStyle(5)  =   "frmACCS216s.frx":03A0
         FormatStyle(6)  =   "frmACCS216s.frx":0478
         FormatStyle(7)  =   "frmACCS216s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS216s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS216s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS216s"
Private Const SCREEN_ID = "ACCS216s"
Private Const TITLE_NAME = "ข้อมูลการขอถอนคืนเงิน"

Private Enum DocumentDate
   STARTDATE = 0
   endDate = 1
End Enum

Private Enum COL
   WD_DOC_DATE
   WD_DOC_NO
   REVENUE_TYPE_NAME
   doc_no
   WD_AMT
   STATUS_NAME
   STEP_FLAG
   APPR_FLAG
   status
   WD_ID
   count
End Enum

Private mClsOrg As clsOrg
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private bFromLoad As Boolean

Private mRevenueTypeId As String
Private mRefDocType As String
Private mWDDocNo As String

Private mCancel As Boolean

Public Property Get pWDDocNO() As String
   pWDDocNO = mWDDocNo
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

    Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim apprFlag As String
Dim stepFlag As String
      
   'ขั้นตอน
   Select Case cboStepFlag.Text
        Case "จัดทำเอกสาร": stepFlag = "1"
        Case "ออกเลขแล้ว": stepFlag = "2"
        Case "ส่งส่วนกลาง": stepFlag = "3"
        Case "กำลังดำเนินการเบิกจ่าย": stepFlag = "4"
        Case "เบิกจ่ายแล้ว": stepFlag = "5"
        Case "โอนเงินแล้ว": stepFlag = "6"
        Case Else: stepFlag = ""
   End Select
      
    'สถานะการอนุมัติ
    Select Case cboApprFlag.listindex
       Case 1: apprFlag = "S"
       Case 2: apprFlag = "Y"
       Case 3: apprFlag = "N"
       Case Else: apprFlag = ""
    End Select
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_BUDGET_YEAR", txtRefBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_DOC_NO", txtWDDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_DOC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_FLAG", stepFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(3).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_FLAG", apprFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID_LOG_IN", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT

   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_LstWithdraw() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstWithdraw", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.WD_ID, "WD_ID")
   Call cls.SetValue(COL.WD_DOC_DATE, "WD_DOC_DATE")
   Call cls.SetValue(COL.WD_DOC_NO, "WD_DOC_NO")
   Call cls.SetValue(COL.REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
   Call cls.SetValue(COL.WD_AMT, "WD_AMT")
   Call cls.SetValue(COL.STEP_FLAG, "STEP_FLAG")
   Call cls.SetValue(COL.APPR_FLAG, "APPR_FLAG")
   Call cls.SetValue(COL.status, "STATUS")
   
   For i = 1 To RowCount
      
      ReDim pData(0 To COL.count) As String
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.WD_ID) = cls.GetValue(COL.WD_ID)
      pData(COL.WD_DOC_DATE) = ThaiDate(cls.GetValue(COL.WD_DOC_DATE))
      pData(COL.WD_DOC_NO) = cls.GetValue(COL.WD_DOC_NO)
      pData(COL.REVENUE_TYPE_NAME) = cls.GetValue(COL.REVENUE_TYPE_NAME)
      pData(COL.WD_AMT) = Format_Money(cls.GetValue(COL.WD_AMT))
      pData(COL.STEP_FLAG) = cls.GetValue(COL.STEP_FLAG)
      pData(COL.APPR_FLAG) = cls.GetValue(COL.APPR_FLAG)
      pData(COL.status) = cls.GetValue(COL.status)

      Select Case val(pData(COL.STEP_FLAG))
         Case 1
               pData(COL.STATUS_NAME) = "จัดทำเอกสาร"
         Case 2
               Select Case pData(COL.APPR_FLAG)
                  Case "Y"
                        pData(COL.STATUS_NAME) = "อนุมัติ"
                  Case "N"
                        pData(COL.STATUS_NAME) = "ไม่อนุมัติให้ถอนคืน"
                  Case Else
                        pData(COL.STATUS_NAME) = "ออกเลขแล้ว"
             End Select
             
         Case 3
             Select Case pData(COL.APPR_FLAG)
                  Case "Y"
                        pData(COL.STATUS_NAME) = "รอดำเนินการเบิกจ่าย"
                  Case "N"
                        pData(COL.STATUS_NAME) = "ไม่อนุมัติให้ถอนคืน"
                  Case Else
                        pData(COL.STATUS_NAME) = "ส่งส่วนกลาง"
             End Select
         
         Case 4
               pData(COL.STATUS_NAME) = "กำลังดำเนินการเบิกจ่าย"
         Case 5
               pData(COL.STATUS_NAME) = "เบิกจ่ายแล้ว"
         Case 6
               pData(COL.STATUS_NAME) = "โอนเงินแล้ว"
        
        End Select
      
      
      mCArray.Add pData
      
   Next i
   
   A2_LstWithdraw = True
   
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstWithdraw")
   err.Raise gErrhandler.LastErrNo, "A2_LstWithdraw", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารเลขที่", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเงินที่ขอถอนคืน", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ขอถอนคืน", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขึ้นตอน/สถานะ", 7, jgexAlignLeft)
      
   m_TotalWidth = 41
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
'   grdData.Columns(1).Width = 1275
'   grdData.Columns(2).Width = 1575
'   grdData.Columns(3).Width = 2790
'   grdData.Columns(4).Width = 1725
'   grdData.Columns(5).Width = 1725
'   grdData.Columns(6).Width = 2000

   Call mCArray.Init(COL.count)
   
   
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCtrl()
On Error GoTo ErrHandle
   Dim ctl As control
   
   For Each ctl In Me.Controls
      Call ClearControlData(ctl)
   Next ctl
   mRevenueTypeId = ""
   mRefDocType = ""

   txtDocTypeName.tag = ""
   mskOrgCode.Text = Format_Org(gUser.org_fullcode)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   cboStepFlag.listindex = 0
   cboApprFlag.listindex = -1
   txtBudgetYear.Text = gUser.Default_Budget_Year
   Call OnOrgChange
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCtrl")
   err.Raise gErrhandler.LastErrNo, "ClearCtrl", gErrhandler.LastErrMsg
End Sub


Private Sub cboApprFlag_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStepFlag_Click()
On Error GoTo ErrHandle
   
   
   Call ClearGrid
   
   If cboStepFlag.Text = "ส่งส่วนกลาง" Or cboStepFlag.Text = "ออกเลขแล้ว" Then
      cboApprFlag.Enabled = True
      cboApprFlag.listindex = 0
   Else
      cboApprFlag.Enabled = False
      cboApprFlag.listindex = -1
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStepFlag_Click")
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

   Call ClearCtrl
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocType_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS224d
   Set frm = New frmACCS224d
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, lblBudgetYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblDivision.Caption, True) Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   frm.pOrgID = mskOrgCode.tag
'   frm.pSendFlag = "Y"
   frm.pServiceOption = "5"
   frm.pBudgetYear = txtBudgetYear.Text
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   Call ClearGrid

   txtDocTypeName.Text = frm.pDocTypeName
   txtDocTypeName.tag = frm.pRevenueTypeId
   mRevenueTypeId = frm.pRevenueTypeId
      
   Call OnDocTypeChange
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnDocTypeChange()
On Error GoTo ErrHandle


   Select Case val(mRevenueTypeId)
      Case 1, 2
         txtDocTypeName.tag = "1"
         mRefDocType = ""
      Case 3, 4
         txtDocTypeName.tag = "2"
         If val(mRevenueTypeId) = 3 Then
            mRefDocType = "EQ"
         Else
            mRefDocType = "PT"
         End If
      Case 5, 6, 7
         txtDocTypeName.tag = "5"
         mRefDocType = "AT"
      Case 14
         txtDocTypeName.tag = "6"
         mRefDocType = "DI"
      Case 15
         txtDocTypeName.tag = "3"
         mRefDocType = "CB"
      Case 16
         txtDocTypeName.tag = "4"
         mRefDocType = "EB"
   End Select
   
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnDocTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnDocTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub OnOrgChange()
On Error GoTo ErrHandle
   
   If (mskOrgCode.tag <> gUser.ORG_ID) And (mskOrgCode.Text <> gConstOrgFormat) Then
        cboStepFlag.Clear
        cboStepFlag.AddItem ("ทั้งหมด")
        cboStepFlag.AddItem ("ส่งส่วนกลาง")
        cboStepFlag.AddItem ("กำลังดำเนินการเบิกจ่าย")
        cboStepFlag.AddItem ("เบิกจ่ายแล้ว")
        cboStepFlag.AddItem ("โอนเงินแล้ว")
        cboStepFlag.listindex = 0
        cboStepFlag.Enabled = True
   Else
       cboStepFlag.Clear
       cboStepFlag.AddItem ("ทั้งหมด")
       cboStepFlag.AddItem ("จัดทำเอกสาร")
       cboStepFlag.AddItem ("ออกเลขแล้ว")
       cboStepFlag.AddItem ("ส่งส่วนกลาง")
       cboStepFlag.AddItem ("กำลังดำเนินการเบิกจ่าย")
       cboStepFlag.AddItem ("เบิกจ่ายแล้ว")
       cboStepFlag.AddItem ("โอนเงินแล้ว")
       cboStepFlag.listindex = 0
       cboStepFlag.Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOrgChange")
   err.Raise gErrhandler.LastErrNo, "OnOrgChange", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   Call OnOrgChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount <= 0 Or grdData.row < 1 Then GoTo BEFORE_EXIT
   mWDDocNo = mCArray(grdData.row, COL.WD_DOC_NO)
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblDivision.Caption, False) Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If txtDocTypeName.Text = "" Then
'      MsgBox GetMsg(Missing_Data, "ประเภทรายรับที่ขอถอนคืน"), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      cmdDocType.SetFocus
'      GoTo BEFORE_EXIT
'   End If
    
   If Trim$(txtBudgetYear.Text) = "" And Trim$(txtRefBudgetYear.Text) = "" Then
        MsgBox "กรุณาระบุข้อมูล" & lblBudgetYear.Caption & " หรือ" & lblRefBudgetYear.Caption & "อย่างน้อย 1 เงื่อนไข", vbExclamation, MSG_TITLE_EXCLAMATION
       mLock.UnlockUI
       txtBudgetYear.SetFocus
       GoTo BEFORE_EXIT
   End If
    
   If Not AccValidate_BudgetYear(txtBudgetYear.Text, lblBudgetYear.Caption, False) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_BudgetYear(txtRefBudgetYear.Text, lblRefBudgetYear.Caption, False) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBudgetYear.Text) <> "" And Trim$(txtRefBudgetYear.Text) <> "" Then
        If (val(Trim$(txtBudgetYear.Text)) < val(Trim$(txtRefBudgetYear.Text))) Then
            MsgBox lblBudgetYear.Caption & " ต้องไม่น้อยกว่า" & lblRefBudgetYear.Caption & " กรุณาระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            txtBudgetYear.SetFocus
            GoTo BEFORE_EXIT
        End If
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(0), mskDate(1), "วันที่จัดทำ", "วันที่จัดทำ (ถึง)", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(2), mskDate(3), "วันที่หนังสือ", "วันที่หนังสือ (ถึง)", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(2).SetFocus
      Else
         mskDate(3).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   cmdSelect.Enabled = A2_LstWithdraw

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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   err.Raise gErrhandler.LastErrNo, "cmdSelect_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call SetUI
   

   Call CenterForm(Me)
   mCancel = True
   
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

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearGrid")
   err.Raise gErrhandler.LastErrNo, "CLearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
    
    
   Dim ctrl As control
   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   Call ClearGrid
   mskOrgCode.Text = Format_Org(gUser.Org_Code)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   cboStepFlag.listindex = 0
   
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearField")
   err.Raise gErrhandler.LastErrNo, "CLearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer
   
   i = 0
   
   Call initGrid
    
   mskOrgCode.Text = Format_Org(gUser.org_fullcode)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
    
   cmdDate(DocumentDate.STARTDATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(DocumentDate.endDate).Picture = LoadResPicture("CALENDAR", 0)
   
    
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cboStepFlag.Clear
   cboStepFlag.AddItem ("ทั้งหมด")
   cboStepFlag.AddItem ("จัดทำเอกสาร")
   cboStepFlag.AddItem ("ออกเลขแล้ว")
   cboStepFlag.AddItem ("ส่งส่วนกลาง")
   cboStepFlag.AddItem ("กำลังดำเนินการเบิกจ่าย")
   cboStepFlag.AddItem ("เบิกจ่ายแล้ว")
   cboStepFlag.AddItem ("โอนเงินแล้ว")
   cboStepFlag.listindex = 0
   
   cboApprFlag.Clear
   cboApprFlag.AddItem ("")
   cboApprFlag.AddItem ("รออนุมัติ")
   cboApprFlag.AddItem ("อนุมัติ")
   cboApprFlag.AddItem ("ไม่อนุมัติ")
   cboApprFlag.listindex = 0
   
   
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, 4)
   Call SetSmartTextBoxProperty(txtRefBudgetYear, i, , eNumberOnly, 4)
   Call SetCtrlProperty(cmdDocType, i)
   Call SetSmartTextBoxProperty(txtWDDocNo, i, , , 20)
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   Call SetSmartTextBoxProperty(txtDocNo, i, , , 40)
   Call SetCtrlProperty(mskDate(2), i)
   Call SetCtrlProperty(cmdDate(2), i)
   Call SetCtrlProperty(mskDate(3), i)
   Call SetCtrlProperty(cmdDate(3), i)
   Call SetCtrlProperty(cboStepFlag, i)
   Call SetCtrlProperty(cboApprFlag, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   cmdSelect.Enabled = False
   txtBudgetYear.Text = gUser.Default_Budget_Year
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   Call SelectData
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
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   mskOrgCode.tag = ""
   txtOrgName.Text = ""
   Call ClearGrid
   cboStepFlag.listindex = -1
   cboStepFlag.Enabled = True
   
       
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   Set mClsOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsOrg, mskOrgCode)
   txtOrgName.Text = mClsOrg.org_name
   Call OnOrgChange
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   
   txtDocTypeName.Text = ""
   txtDocTypeName.tag = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefBudgetYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtWDDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtWDDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

