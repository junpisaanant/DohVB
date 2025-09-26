VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS390 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14655
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9375
   ScaleWidth      =   14655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   0
      TabIndex        =   24
      Top             =   6480
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   873
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   20
      Top             =   6480
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1635
      Left            =   60
      TabIndex        =   13
      Top             =   30
      Width           =   11530
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10180
         TabIndex        =   11
         Top             =   610
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10180
         TabIndex        =   10
         Top             =   200
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1275
         Left            =   90
         TabIndex        =   14
         Top             =   180
         Width           =   10040
         Begin VB.ComboBox cboPartType 
            Height          =   315
            ItemData        =   "frmEMSS390.frx":0000
            Left            =   7275
            List            =   "frmEMSS390.frx":000D
            TabIndex        =   26
            Text            =   "cboPartType"
            Top             =   840
            Width           =   2295
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            ItemData        =   "frmEMSS390.frx":0030
            Left            =   7275
            List            =   "frmEMSS390.frx":003D
            TabIndex        =   9
            Text            =   "cboStatus"
            Top             =   480
            Width           =   2295
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   840
            Width           =   340
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   5025
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   840
            Width           =   340
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2310
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   480
            Width           =   340
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2310
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   120
            Width           =   340
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            ItemData        =   "frmEMSS390.frx":0060
            Left            =   7275
            List            =   "frmEMSS390.frx":006D
            TabIndex        =   8
            Text            =   "cboType"
            Top             =   120
            Width           =   2295
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2670
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   120
            Width           =   3180
            _ExtentX        =   5609
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
            Height          =   315
            Index           =   0
            Left            =   1620
            TabIndex        =   0
            Top             =   120
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   2670
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   480
            Width           =   3180
            _ExtentX        =   5609
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
            Height          =   315
            Index           =   1
            Left            =   1620
            TabIndex        =   2
            Top             =   480
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1620
            TabIndex        =   4
            Top             =   840
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   3780
            TabIndex        =   6
            Top             =   840
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการเบิก"
            Height          =   195
            Left            =   6075
            TabIndex        =   27
            Top             =   900
            Width           =   1110
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะใบเบิก"
            Height          =   195
            Left            =   6240
            TabIndex        =   21
            Top             =   540
            Width           =   945
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบเบิก / ใบจ้าง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   150
            TabIndex        =   19
            Top             =   900
            Width           =   1395
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   1
            Left            =   3480
            TabIndex        =   18
            Top             =   900
            Width           =   180
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1290
            TabIndex        =   17
            Top             =   510
            Width           =   255
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   285
            TabIndex        =   16
            Top             =   180
            Width           =   1260
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทใบเบิก"
            Height          =   195
            Left            =   6150
            TabIndex        =   15
            Top             =   180
            Width           =   1035
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   12
      Top             =   6540
      Width           =   1200
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4785
      Left            =   60
      TabIndex        =   25
      Top             =   1680
      Width           =   11530
      _ExtentX        =   20346
      _ExtentY        =   8440
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      ColumnAutoResize=   -1  'True
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   9
      Column(1)       =   "frmEMSS390.frx":0090
      Column(2)       =   "frmEMSS390.frx":01B8
      Column(3)       =   "frmEMSS390.frx":02C0
      Column(4)       =   "frmEMSS390.frx":03F4
      Column(5)       =   "frmEMSS390.frx":0530
      Column(6)       =   "frmEMSS390.frx":0654
      Column(7)       =   "frmEMSS390.frx":079C
      Column(8)       =   "frmEMSS390.frx":08C4
      Column(9)       =   "frmEMSS390.frx":09E8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS390.frx":0ADC
      FormatStyle(2)  =   "frmEMSS390.frx":0BBC
      FormatStyle(3)  =   "frmEMSS390.frx":0D18
      FormatStyle(4)  =   "frmEMSS390.frx":0DC8
      FormatStyle(5)  =   "frmEMSS390.frx":0E7C
      FormatStyle(6)  =   "frmEMSS390.frx":0F54
      ImageCount      =   0
      PrinterProperties=   "frmEMSS390.frx":100C
   End
End
Attribute VB_Name = "frmEMSS390"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private mOrgFrom As String
Private mOrgTo As String
Private mTypeFrom As String
Private mTypeTo As String
Private mDateFrom As String
Private mDateTo As String
Private mMskID As String
Private mDocNO As String
Private mDocSTATUS As String
Private mOrgId(1) As String
Private mOrgCode(1) As String
Private mOrgSubCode(1) As String
Private mOrgName(1) As String
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS390"
Private Const TITLE_NAME = "สืบค้นข้อมูลใบเบิกจ่ายอะไหล่และใบจ้างซ่อม"
Private mLock As clsLockUI

Private Enum COL
    C_NO = 0
    C_ORG_CODE
    C_DOC_NO
    C_DOC_DATE
    C_DOC_TYPE
    C_DOH_NO
    C_DOC_STATUS
    C_PART_AMT
    C_SERVICE_AMT
    C_TOTAL_AMT
    C_REF_DOC_NO
    C_ORG_NAME
    C_COUNT
End Enum

Private Sub cboPartType_Click()
   On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboPartType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
   On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
   On Error GoTo ErrHandle

   Call ClearGrid
   
   If cboType.Text = "ใบจ้างซ่อม" Then
        Label3.Visible = False
        cboPartType.Visible = False
   Else
        Label3.Visible = True
        cboPartType.Visible = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtOrgName(0).Text = ""
   txtOrgName(1).Text = ""
   mskOrgCode(0).Text = gConstOrgFormat
   mskOrgCode(1).Text = gConstOrgFormat
   cboType.listindex = 0
   cboStatus.listindex = 0
   cboPartType.listindex = 0

   Call ClearGrid
   ctlPrintFile.ClearField
   Me.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   ctlPrintFile.ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.gService_Type = gUser.Org_Level
   frm.show vbModal
   If Not frm.SelectCancel Then
      mOrgId(index) = frm.gOrg_ID
      mOrgCode(index) = frm.gOrg_Code
      mOrgSubCode(index) = frm.gORG_SUBCODE
      mskOrgCode(index).Text = mOrgCode(index) & "-" & mOrgSubCode(index)
      mOrgName(index) = frm.gOrg_Name
      txtOrgName(index).Text = mOrgName(index)
   End If
   Unload frm
      
   Me.Enabled = True
   If mskOrgCode(index).Enabled Then
      mskOrgCode(index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode(0).Text <> gConstOrgAddressFormat And Len(txtOrgName(0).Text) = 0 Then
      If Not GetOrg(0) Then
         Me.Enabled = True
         If mskOrgCode(0).Enabled Then
            mskOrgCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If mskOrgCode(1).Text <> gConstOrgAddressFormat And Len(txtOrgName(1).Text) = 0 Then
      If Not GetOrg(1) Then
         Me.Enabled = True
         If mskOrgCode(1).Enabled Then
            mskOrgCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
 
   If Not SrhAllPartService Then
      GoTo BEFORE_EXIT
   End If

   If mCArray.ItemCount > 0 Then
      cmdPrint.Enabled = True
      ctlPrintFile.Enabled = True
   Else
      cmdPrint.Enabled = False
      ctlPrintFile.Enabled = False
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

Private Sub cmdExit_Click()
   Me.Hide
   Unload Me
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   Me.Enabled = True
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
   On Error GoTo ErrHandle
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   mskOrgCode(0).Mask = gConstOrgAddressMask
   mskOrgCode(1).Mask = gConstOrgAddressMask
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก/ใบจ้าง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเบิก/จ้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทใบเบิก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะใบเบิก/จ้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าอะไหล่และวัสดุ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าจ้างซ่อม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมทั้งสิ้น", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างถึง", 4, jgexAlignLeft)
   m_TotalWidth = 20
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = False
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Dim separateChar As String
   Dim pCondition As String
   
   separateChar = ""
  If Trim$(mOrgFrom) <> gConstOrgAddressFormat Then
      If Trim$(mOrgTo) <> gConstOrgAddressFormat And Trim$(mOrgTo) <> Trim$(mOrgFrom) Then
         pCondition = "ศูนย์เครื่องจักรกล: " & mskOrgCode(0).Text & " ถึง " & mskOrgCode(1).Text
      Else
         pCondition = pCondition & separateChar & "ศูนย์เครื่องจักรกล: " & mOrgFrom
      End If
      separateChar = ", "
   End If
   
   If mDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & lblDate(0).Caption & ":" & mDateFrom
      If mDateTo <> gConstMskDate And mDateTo <> mDateFrom Then
         pCondition = pCondition & " ถึง " & mDateTo
      End If
      separateChar = ", "
   End If
   
   pCondition = pCondition & separateChar & " ประเภทใบเบิก: " & cboType.Text
   pCondition = pCondition & ", สถานะใบเบิก " & cboStatus.Text
   
   If cboType.Text <> "ใบจ้างซ่อม" Then
      pCondition = pCondition & ", ประเภทการเบิก: " & cboPartType.Text
   End If
   

   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.ConditionNotBold = True
   ctlPrintFile.UseDefault = False
   ctlPrintFile.MarginLeft = 600
   ctlPrintFile.MarginRight = 600
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = mScreenNo
   ctlPrintFile.PrintColumn = COL.C_COUNT
    
   ctlPrintFile.HeaderFormat = "^8|^10|^30|^15|^15|^20|^20|^20|^20|^20|^32;"
   ctlPrintFile.DataFormat = "^8|^10|<30|^15|^15|^20|<20|>20|>20|>20|<32;"
   ctlPrintFile.fontSize = 10
   Call ctlPrintFile.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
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
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me)
   Call initGrid
   Call SETUI

   ctlPrintFile.Enabled = False
   ctlPrintFile.SCREEN_NO = mScreenNo
   
   mOrgId(0) = gUser.ORG_ID
   mOrgCode(0) = gUser.Org_Code
   mOrgSubCode(0) = gUser.Org_SubCode
   mOrgName(0) = gUser.ORG_NAME
   mskOrgCode(0).Text = mOrgCode(0) & "-" & mOrgSubCode(0)
   txtOrgName(0).Text = mOrgName(0)
   
'   Init Data ประเภทใบเบิก
   cboType.Clear
   cboType.AddItem ("ทั้งหมด")
   cboType.AddItem ("ใบเบิกจ่ายอะไหล่")
   cboType.AddItem ("ใบจ้างซ่อม")
   cboType.listindex = 0
   
   'Init Data สถานะใบเบิก
   cboStatus.Clear
   cboStatus.AddItem ("ทั้งหมด")
   cboStatus.AddItem ("รออนุมัติ")
   cboStatus.AddItem ("อนุมัติ")
   cboStatus.AddItem ("ขอซื้อขอจ้าง")
   cboStatus.AddItem ("อยู่ระหว่างจัดซื้อจัดจ้าง")
   cboStatus.AddItem ("รับอะไหล่แล้ว")
   cboStatus.listindex = 0
   
    'Init Data ประเภทการเบิก
    cboPartType.Clear
    cboPartType.AddItem ("ทั้งหมด")
    cboPartType.AddItem ("เบิกเพื่อซ่อม")
    cboPartType.AddItem ("เบิกเพื่อ Stock")
    cboPartType.listindex = 0
       
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS381 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ListIndexID(Combo1 As ComboBox) As Long
On Error GoTo ErrHandle
   Dim pData As Long
   
   If Combo1.listindex = -1 Then
      pData = FindStringIndex(Combo1, Combo1.Text, True)
   Else
      pData = Combo1.listindex
   End If
   ListIndexID = pData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListIndexID")
   err.Raise gErrhandler.LastErrNo, "ListIndexID", gErrhandler.LastErrMsg
End Function

Private Function SrhAllPartService() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim strDate0 As String
   Dim strDate1 As String
   Dim strOrgCode0 As String
   Dim strOrgCode1 As String
   Dim sDocType As String
   Dim sDocStatus As String
   Dim sPartType As String
   Dim sDohNo As String
   
   SrhAllPartService = False
   
  'เงื่อนไข ศูนย์เครื่องจักรกล
   strOrgCode1 = Format_OrgAddress(mskOrgCode(1).Text, False)
   If mskOrgCode(0).Text <> gConstOrgAddressFormat Then
      strOrgCode0 = Format_OrgAddress(mskOrgCode(0).Text, False)
      If mskOrgCode(1).Text = gConstOrgAddressFormat Then
         strOrgCode1 = strOrgCode0
      End If
   Else
      strOrgCode0 = ""
      strOrgCode1 = ""
   End If
   
'   เงื่อนไขวันที่ใบเบิก / จ้าง
   If mskDate(0).Text <> gConstMskDate Then
      strDate0 = DateDMY2YMD(mskDate(0).Text)
   Else
      strDate0 = ""
   End If
   If mskDate(1).Text <> gConstMskDate Then
      strDate1 = DateDMY2YMD(mskDate(1).Text)
   Else
      If strDate0 <> gConstMskDate Then
         strDate1 = strDate0
      Else
         strDate1 = ""
      End If
   End If
      
   Select Case cboType.listindex
      Case 0:   sDocType = "A"
      Case 1:   sDocType = "P"
      Case 2:   sDocType = "R"
      Case Else
         sDocType = "A"
   End Select
   
   Select Case cboStatus.listindex
      Case 1
         sDocStatus = "2"  ' รออนุมัติ
      Case 2
         sDocStatus = "3"   'อนุมัติ
      Case 3
         sDocStatus = "4"   ' ขอซื้อขอจ้าง
      Case 4
         sDocStatus = "5"    ' ระหว่างจัดซื้อ
      Case 5
         sDocStatus = "6"    ' รับอะไหล่แล้ว
      Case Else
         sDocStatus = "1"    'ทั้งหมด
   End Select
   
   sPartType = ""
   If cboType.Text <> "ใบจ้างซ่อม" Then
        Select Case cboPartType.listindex
           Case 1
              sPartType = "R"
           Case 2
              sPartType = "S"
           Case Else
              sPartType = ""
        End Select
   End If

   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_FR", strOrgCode0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_TO", strOrgCode1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_FR", strDate0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", strDate1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", sDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE", sPartType) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E4_SrhAllPartService", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   With cls
      If Not .init(gSASc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(COL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(COL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(COL.C_DOC_NO, "DOC_NO")
      Call .SetValue(COL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(COL.C_DOC_TYPE, "DOC_TYPE")
      Call .SetValue(COL.C_DOH_NO, "DOH_NO")
      Call .SetValue(COL.C_DOC_STATUS, "DOC_STATUS")
      Call .SetValue(COL.C_PART_AMT, "PART_AMT")
      Call .SetValue(COL.C_SERVICE_AMT, "SERVICE_AMT")
      Call .SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
      Call .SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   
      For i = 0 To RowCount - 1
         pData(COL.C_NO) = i + 1
         pData(COL.C_ORG_CODE) = Format_OrgAddress(.GetValue(COL.C_ORG_CODE))
         pData(COL.C_ORG_NAME) = .GetValue(COL.C_ORG_NAME)
         pData(COL.C_DOC_NO) = .GetValue(COL.C_DOC_NO)
         pData(COL.C_DOC_DATE) = ThaiDate(.GetValue(COL.C_DOC_DATE))
         pData(COL.C_DOC_TYPE) = .GetValue(COL.C_DOC_TYPE)
         sDohNo = .GetValue(COL.C_DOH_NO)
         If sDohNo <> "" Then
            pData(COL.C_DOH_NO) = Format_Machine(sDohNo)
         Else
            pData(COL.C_DOH_NO) = ""
         End If
         pData(COL.C_DOC_STATUS) = .GetValue(COL.C_DOC_STATUS)
         pData(COL.C_PART_AMT) = Format_Number(.GetValue(COL.C_PART_AMT))
         pData(COL.C_SERVICE_AMT) = Format_Number(.GetValue(COL.C_SERVICE_AMT))
         pData(COL.C_TOTAL_AMT) = Format_Number(.GetValue(COL.C_TOTAL_AMT))
         pData(COL.C_REF_DOC_NO) = .GetValue(COL.C_REF_DOC_NO)

         mCArray.Add pData
      Next i
      
  
   End With

   mDateFrom = mskDate(0).Text
   mDateTo = mskDate(1).Text
   mOrgFrom = mskOrgCode(0).Text & " " & txtOrgName(0).Text
   mOrgTo = mskOrgCode(1).Text & " " & txtOrgName(1).Text
   
   SrhAllPartService = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SrhAllPartService")
   err.Raise gErrhandler.LastErrNo, "SrhAllPartService", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(index As Integer)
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim IsFromSetFocus As Boolean
   Dim enErrorType As Enum_ErrorType
   
   ValidateData = False
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), True, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
      Else
         If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not EmsValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ใบเบิก / ใบจ้าง (จาก)", "วันที่ใบเบิก / ใบจ้าง (ถึง)", , , , enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskDate(0), mskDate(1), enErrorType)
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskOrgCode_Change(index As Integer)
   On Error GoTo ErrHandle
   txtOrgName(index).Text = ""
   Call ClearGrid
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode(index) Then
      GoTo BEFORE_EXIT
   End If
   If Not GetOrg(index) Then
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   If mskOrgCode(index).Enabled Then
      Call SetHighLightMaskEdBox(mskOrgCode(index))
   End If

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

Private Function GetOrg(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strTemp As String

   GetOrg = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   strTemp = ReplaceMask(mskOrgCode(index).Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode(index).Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   txtOrgName(index).Text = strData
   GetOrg = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function

Private Function ValidateOrgCode(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String
   Dim strCaption As String
   
   ValidateOrgCode = False
      
   If index = 0 Then
      strCaption = "จากหน่วยงาน"
   Else
      strCaption = "ถึงหน่วยงาน"
   End If
   
   If index <> 0 And mskOrgCode(index).Text = gConstOrgAddressFormat Then
      ValidateOrgCode = True
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode(index).Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode(index).Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function






