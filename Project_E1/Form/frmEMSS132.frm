VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS132 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6285
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10530
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   10530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   150
      TabIndex        =   15
      Top             =   5835
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1815
      Left            =   150
      TabIndex        =   17
      Top             =   60
      Width           =   10260
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   6900
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   3180
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1020
         Width           =   375
      End
      Begin VB.CommandButton cmdDOH 
         Caption         =   "..."
         Height          =   300
         Left            =   6900
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8640
         TabIndex        =   12
         Top             =   300
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8640
         TabIndex        =   13
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6900
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3180
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1395
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDoc_id 
         Height          =   315
         Left            =   1710
         TabIndex        =   3
         Top             =   630
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
         Left            =   1710
         TabIndex        =   8
         Top             =   1395
         Width           =   1395
         _ExtentX        =   2461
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
         Left            =   5460
         TabIndex        =   10
         Top             =   1395
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskDoh_id 
         Height          =   300
         Left            =   5460
         TabIndex        =   1
         Top             =   270
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtApprNo 
         Height          =   315
         Left            =   1710
         TabIndex        =   0
         Top             =   240
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
         Index           =   2
         Left            =   1710
         TabIndex        =   4
         Top             =   1020
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   5460
         TabIndex        =   6
         Top             =   1020
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5220
         TabIndex        =   24
         Top             =   1080
         Width           =   180
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่อนุมัติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   915
         TabIndex        =   23
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่อนุมัติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   885
         TabIndex        =   22
         Top             =   300
         Width           =   780
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบโอนย้าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   540
         TabIndex        =   21
         Top             =   630
         Width           =   1125
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3840
         TabIndex        =   20
         Top             =   285
         Width           =   1560
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5220
         TabIndex        =   19
         Top             =   1440
         Width           =   180
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   945
         TabIndex        =   18
         Top             =   1410
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9210
      TabIndex        =   16
      Top             =   5835
      Width           =   1230
   End
   Begin GridEX20.GridEX GridPolice 
      Height          =   3765
      Left            =   150
      TabIndex        =   14
      Top             =   1980
      Width           =   10290
      _ExtentX        =   18150
      _ExtentY        =   6641
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   8
      Column(1)       =   "frmEMSS132.frx":0000
      Column(2)       =   "frmEMSS132.frx":0150
      Column(3)       =   "frmEMSS132.frx":02A0
      Column(4)       =   "frmEMSS132.frx":03E8
      Column(5)       =   "frmEMSS132.frx":04E8
      Column(6)       =   "frmEMSS132.frx":05D4
      Column(7)       =   "frmEMSS132.frx":06C4
      Column(8)       =   "frmEMSS132.frx":07B4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS132.frx":08AC
      FormatStyle(2)  =   "frmEMSS132.frx":0A08
      FormatStyle(3)  =   "frmEMSS132.frx":0AB8
      FormatStyle(4)  =   "frmEMSS132.frx":0B6C
      FormatStyle(5)  =   "frmEMSS132.frx":0C44
      FormatStyle(6)  =   "frmEMSS132.frx":0CFC
      ImageCount      =   0
      PrinterProperties=   "frmEMSS132.frx":0DDC
   End
End
Attribute VB_Name = "frmEMSS132"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS132"
Private Const SCREEN_ID = "EMSS132"
Private Const TITLE_NAME = "ค้นหาการโอนย้ายสังกัดเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private Const CONST_COL_COUNT = 16
Private Const CONST_APPR_NO = 0           'เลขที่อนุมัติ
Private Const CONST_APPR_DATE = 1          'วันที่โอนย้าย
Private Const CONST_DOC_NO = 2            'เลขที่หนังสืออนุมัติ พ.1-26
Private Const CONST_OLD_ORG_NAME = 3          '
Private Const CONST_NEW_ORG_NAME = 4          '
Private Const CONST_ORG_NAME = 5          'ชื่อหน่วยงานผู้บันทึก
Private Const CONST_CREATE_USER = 6       'ผู้สร้าง
Private Const CONST_CREATE_DATETIME = 7   'วันที่สร้าง
Private Const CONST_UPDATE_USER = 8       'ผู้ปรับปรุง
Private Const CONST_UPDATE_DATETIME = 9   'วันที่ปรับปรุง
Private Const CONST_TRANS_ID = 10          'รหัสอ้างอิงเลขที่หนังสืออนุมัติ
Private Const CONST_DOH_ID = 11           'รหัสอ้างอิงหมายเลขรหัสกรม
Private Const CONST_DOC_ORG_ID = 12        'หน่วยงานผู้บันทึก
Private Const CONST_DOH_NO = 13            'หมายเลขรหัสกรม
Private Const CONST_OLD_ORG_ID = 14            '
Private Const CONST_NEW_ORG_ID = 15            '
Private m_Cancel As Boolean
Private mDoc_id As String
Private mApprNo As String
Private mOldOrgId As String
Private mNewOrgId As String
Private mTransId As String

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDoc_id() As String
   gDoc_id = mDoc_id
End Property
Public Property Get gNewOrgId() As String
   gNewOrgId = mNewOrgId
End Property
Public Property Get gOldOrgId() As String
   gOldOrgId = mOldOrgId
End Property
Public Property Get gApprNo() As String
   gApprNo = mApprNo
End Property
Public Property Get gTransId() As String
   gTransId = mTransId
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   
   If Not MyChooseClick Then GoTo BEFORE_EXIT
   Unload Me
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDOH_Click()
On Error GoTo ErrHandle

   Dim frm As frmEMSS128
   Set frm = New frmEMSS128
   
   Load frm
   frm.Show vbModal
   
   If frm.DOH_NO = "" Then GoTo BEFORE_EXIT
   MskDoh_id.Text = frm.DOH_NO
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDOH_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
   m_Cancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim ErrCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mArray.Clear
   mGridEX.DataClear
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData(ErrCode) Then
      If ErrCode <> RET_DATA_NOT_FOUND Then Call ClearField: GoTo BEFORE_EXIT
      cmdChoose.enabled = False: GoTo BEFORE_EXIT
   End If
   cmdChoose.enabled = True
   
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
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskDoh_id.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskDoh_id.Mask = gConstMachineMask8
   End If
   cmdChoose.enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
      .Item(2).Picture = LoadResPicture("CALENDAR", 0)
      .Item(3).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = gConstMskDate
         ElseIf obj.Name = MskDoh_id.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
         End If
      End If
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS132 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridPolice_DblClick()
On Error GoTo ErrHandle


   If Not MyChooseClick Then GoTo BEFORE_EXIT
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridPolice_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridPolice_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   
   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridPolice_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mArray.Clear
      mGridEX.DataClear
      cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mArray.Clear
      cmdChoose.enabled = False
      mGridEX.Rebind
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskDoh_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskDoh_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDoc_id_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridPolice, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อนุมัติ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่อนุมัติ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบโอนย้าย", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ต้นสังกัดเดิม", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ต้นสังกัดใหม่", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานผู้บันทึก", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ปรับปรุง", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับปรุง", 2, jgexAlignCenter)

m_TotalWidth = 25
   
Call CrateGrid(GridPolice, m_GXColumns, m_TotalWidth, 480)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridPolice, mArray, , False)

mGridEX.ColumnFormat(CONST_DOC_NO + 1) = cfNone
mGridEX.ColumnFormat(CONST_DOH_NO + 1) = cfNone
mGridEX.ColumnFormat(CONST_APPR_DATE + 1) = cfNone
mGridEX.ColumnFormat(CONST_ORG_NAME + 1) = cfNone
mGridEX.ColumnFormat(CONST_CREATE_USER + 1) = cfNone
mGridEX.ColumnFormat(CONST_CREATE_DATETIME + 1) = cfNone
mGridEX.ColumnFormat(CONST_UPDATE_USER + 1) = cfNone
mGridEX.ColumnFormat(CONST_UPDATE_DATETIME + 1) = cfNone

GridPolice.Columns(CONST_DOC_NO + 1).Width = 2960

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function LoadData(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sDoc_id As String, sDoc_id_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
'Dim sApprNo As String
Dim sApprDateFrom As String
Dim sApprDateTo As String
Dim cls As clsPipeData
Dim i As Long

   LoadData = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
'   sDoc_id = ReplaceStarWithPercent(Trim$(txtDoc_id.Text), sDoc_id_like)
'   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_LIKE", sDoc_id_like) Then GoTo BEFORE_EXIT
'
   If Trim$(txtApprNo.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "APPR_NO", Trim$(txtApprNo.Text)) Then GoTo BEFORE_EXIT
   End If
   If Trim$(txtDoc_id.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtDoc_id.Text)) Then GoTo BEFORE_EXIT
   End If
   If MskDoh_id.Text <> sFormat Then
      sDOH_ID = Format_Machine(MskDoh_id, False)
      If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDOH_ID) Then GoTo BEFORE_EXIT
   End If
   If mskDate(2).Text <> gConstMskDate Then
      sApprDateFrom = DateDMY2YMD(Trim$(mskDate(2).Text))
      If Not SASDAddVar(gSaSc, pSASD, "S_APPR_DATE", sApprDateFrom) Then GoTo BEFORE_EXIT
   End If
   If mskDate(3).Text <> gConstMskDate Then
      sApprDateTo = DateDMY2YMD(Trim$(mskDate(3).Text))
      If Not SASDAddVar(gSaSc, pSASD, "E_APPR_DATE", sApprDateTo) Then GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text <> gConstMskDate Then
      sDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "S_DOC_DATE", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSaSc, pSASD, "E_DOC_DATE", sDateTo) Then GoTo BEFORE_EXIT
   End If

'
   If Not CallService(gSaSc, "E1_LstTransNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, ErrCode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   
   
   Call cls.SetValue(CONST_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONST_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONST_APPR_DATE, "APPR_DATE")
   Call cls.SetValue(CONST_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(CONST_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(CONST_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(CONST_TRANS_ID, "TRANS_ID")
   Call cls.SetValue(CONST_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONST_DOC_ORG_ID, "DOC_ORG_ID")
   Call cls.SetValue(CONST_APPR_NO, "APPR_NO")
   Call cls.SetValue(CONST_OLD_ORG_ID, "OLD_ORG_ID")
   Call cls.SetValue(CONST_NEW_ORG_ID, "NEW_ORG_ID")
   Call cls.SetValue(CONST_OLD_ORG_NAME, "OLD_ORG_NAME")
   Call cls.SetValue(CONST_NEW_ORG_NAME, "NEW_ORG_NAME")

   ReDim pData(CONST_COL_COUNT - 1) As String

   mArray.Clear

   
   For i = 0 To Rowcount - 1
      pData(CONST_DOC_NO) = cls.GetValue(CONST_DOC_NO)
      pData(CONST_DOH_NO) = cls.GetValue(CONST_DOH_NO)
      pData(CONST_APPR_DATE) = ThaiDate(cls.GetValue(CONST_APPR_DATE))
      pData(CONST_ORG_NAME) = cls.GetValue(CONST_ORG_NAME)
      pData(CONST_CREATE_USER) = cls.GetValue(CONST_CREATE_USER)
      pData(CONST_CREATE_DATETIME) = ThaiDate(cls.GetValue(CONST_CREATE_DATETIME))
      pData(CONST_UPDATE_USER) = cls.GetValue(CONST_UPDATE_USER)
      pData(CONST_UPDATE_DATETIME) = ThaiDate(cls.GetValue(CONST_UPDATE_DATETIME))
      pData(CONST_TRANS_ID) = cls.GetValue(CONST_TRANS_ID)
      pData(CONST_DOH_ID) = cls.GetValue(CONST_DOH_ID)
      pData(CONST_DOC_ORG_ID) = cls.GetValue(CONST_DOC_ORG_ID)
      pData(CONST_APPR_NO) = cls.GetValue(CONST_APPR_NO)
      pData(CONST_OLD_ORG_ID) = cls.GetValue(CONST_OLD_ORG_ID)
      pData(CONST_NEW_ORG_ID) = cls.GetValue(CONST_NEW_ORG_ID)
      pData(CONST_OLD_ORG_NAME) = cls.GetValue(CONST_OLD_ORG_NAME)
      pData(CONST_NEW_ORG_NAME) = cls.GetValue(CONST_NEW_ORG_NAME)
 
      mArray.Add pData
   Next i

   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   ValidateData = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If MskDoh_id.Text <> sFormat Then
      If Not Validate_MskMachine(MskDoh_id, True, Label2.Caption) Then
         mLock.UnlockUI
         If MskDoh_id.enabled Then MskDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not Validate_Date(mskDate(2).Text, , , "วันที่อนมัติ", , False) Then
      mLock.UnlockUI
      mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(3).Text, , , "วันที่อนมัติถึง", , False) Then
      mLock.UnlockUI
      mskDate(3).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(0).Text, , , "วันที่จัดทำ", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, , , "วันที่ถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1), "วันที่จัดทำ", "วันที่ถึง", False) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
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
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mApprNo = mArray.data(GridPolice.RowIndex(GridPolice.row), CONST_APPR_NO)
      mDoc_id = mArray.data(GridPolice.RowIndex(GridPolice.row), CONST_DOC_NO)
      mOldOrgId = mArray.data(GridPolice.RowIndex(GridPolice.row), CONST_OLD_ORG_ID)
      mNewOrgId = mArray.data(GridPolice.RowIndex(GridPolice.row), CONST_NEW_ORG_ID)
      mTransId = mArray.data(GridPolice.RowIndex(GridPolice.row), CONST_TRANS_ID)
      m_Cancel = False
      Unload Me
'   Else
'      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      cmdSearch.SetFocus
'      GoTo BEFORE_EXIT
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

