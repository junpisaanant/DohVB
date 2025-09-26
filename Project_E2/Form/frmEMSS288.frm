VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS288 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7665
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12150
   LinkTopic       =   "Form1"
   ScaleHeight     =   7665
   ScaleWidth      =   12150
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1350
      TabIndex        =   18
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   9
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         Locked          =   -1  'True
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
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   8
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10455
      TabIndex        =   12
      Top             =   6615
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1410
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmEMSS288.frx":0000
         Left            =   5625
         List            =   "frmEMSS288.frx":0002
         TabIndex        =   5
         Top             =   960
         Width           =   2175
      End
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   1575
         TabIndex        =   2
         Top             =   630
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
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
      Begin VB.ComboBox cboRenterType 
         Height          =   315
         ItemData        =   "frmEMSS288.frx":0004
         Left            =   1575
         List            =   "frmEMSS288.frx":0006
         TabIndex        =   1
         Top             =   270
         Width           =   2655
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10050
         TabIndex        =   7
         Top             =   630
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10050
         TabIndex        =   6
         Top             =   270
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtRenterTaxID 
         Height          =   315
         Left            =   5625
         TabIndex        =   3
         Top             =   630
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   1575
         TabIndex        =   4
         Top             =   990
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         Height          =   195
         Left            =   5085
         TabIndex        =   19
         Top             =   990
         Width           =   465
      End
      Begin VB.Label lblRenterTaxID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขประจำตัวผู้เสียภาษี"
         Height          =   255
         Left            =   3735
         TabIndex        =   17
         Top             =   630
         Width           =   1815
      End
      Begin VB.Label lblRenterName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้เช่า"
         Height          =   195
         Left            =   945
         TabIndex        =   16
         Top             =   990
         Width           =   555
      End
      Begin VB.Label lblRenterType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทผู้เช่า"
         Height          =   195
         Left            =   585
         TabIndex        =   15
         Top             =   270
         Width           =   915
      End
      Begin VB.Label lblRenterCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผู้เช่า"
         Height          =   195
         Left            =   855
         TabIndex        =   14
         Top             =   630
         Width           =   645
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5070
      Left            =   30
      TabIndex        =   13
      Top             =   1425
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   8943
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS288.frx":0008
      FormatStyle(2)  =   "frmEMSS288.frx":00E8
      FormatStyle(3)  =   "frmEMSS288.frx":0244
      FormatStyle(4)  =   "frmEMSS288.frx":02F4
      FormatStyle(5)  =   "frmEMSS288.frx":03A8
      FormatStyle(6)  =   "frmEMSS288.frx":0480
      FormatStyle(7)  =   "frmEMSS288.frx":0538
      ImageCount      =   0
      PrinterProperties=   "frmEMSS288.frx":0558
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7500
      Top             =   6630
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS288"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS288"
Private Const SCREEN_ID = "EMSS288"
Private Const TITLE_NAME = "สืบค้นทะเบียนผู้เช่า"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private isNotShowAllOrg As Boolean
Private mRenterType As String
Private mStatus As String
Private mClsReport As clsReport
Private mErrCode As Long

' ************************* For Render Grid ***************************
Private Const CONST_COL_COUNT = 9
Private Const CONST_RENTER_TYPE = 0
Private Const CONST_RENTER_CODE = 1
Private Const CONST_RENTER_NAME = 2
Private Const CONST_RENTER_TAX_ID = 3
Private Const CONST_RENTER_ADDR = 4
Private Const CONST_RENTER_PRV = 5
Private Const CONST_RENTER_POSTCODE = 6
Private Const CONST_RENTER_TEL = 7
Private Const CONST_RENTER_FAX = 8

Private Const CONST_RENTER_TYPE_NULL = 0
Private Const CONST_RENTER_TYPE_A = 1 ' กรมทางหลวง
Private Const CONST_RENTER_TYPE_B = 2 'หน่วยงานราชการอื่น
Private Const CONST_RENTER_TYPE_C = 3 'เอกชนนิติบุคคล
Private Const CONST_RENTER_TYPE_D = 4 'บุคคลธรรมดา

Private Const CONST_STATUS_NULL = 0
Private Const CONST_STATUS_Y = 1 ' ใช้งาน
Private Const CONST_STATUS_N = 2 'ยกเลิก

Public Property Let notShowAllOrg(value As Boolean)
   isNotShowAllOrg = value
End Property


Private Sub initCombo()
On Error GoTo ErrHandle

' ************** Combo_RenterType **************
   cboRenterType.AddItem ""
   If isNotShowAllOrg Then
      Call cboRenterType.AddItem(RENTER_TYPE_DESC_B)
      Call cboRenterType.AddItem(RENTER_TYPE_DESC_C)
      Call cboRenterType.AddItem(RENTER_TYPE_DESC_D)
   Else
      Call cboRenterType.AddItem(RENTER_TYPE_DESC_A)
      Call cboRenterType.AddItem(RENTER_TYPE_DESC_B)
      Call cboRenterType.AddItem(RENTER_TYPE_DESC_C)
      Call cboRenterType.AddItem(RENTER_TYPE_DESC_D)
   End If
   cboRenterType.listindex = -1
   mRenterType = ""
   
' ************** Combo_Status **************
   cboStatus.AddItem ""
   'Call cboStatus.AddItem
   Call cboStatus.AddItem(gOK)
   Call cboStatus.AddItem(gCancel)
   cboStatus.listindex = -1
   mStatus = ""
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทผู้เช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขประจำตัวผู้เสียภาษี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ที่อยู่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จังหวัด", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสไปรษณีย์", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โทรศัพท์", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โทรสาร", 4, jgexAlignCenter)

   m_TotalWidth = 43

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT + 1)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind
   
   grdData.Columns(1).Width = 915
   grdData.Columns(2).Width = 2505
   grdData.Columns(3).Width = 1155
   grdData.Columns(4).Width = 3435
   grdData.Columns(5).Width = 2010
   grdData.Columns(6).Width = 2925
   grdData.Columns(7).Width = 1485
   grdData.Columns(8).Width = 1215
   grdData.Columns(9).Width = 1200
   grdData.Columns(10).Width = 1290

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboRenterType_Change()
On Error GoTo ErrHandle

   If isNotShowAllOrg Then
      If cboRenterType.listindex = CONST_RENTER_TYPE_NULL Then
         mRenterType = ""
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_B - 1 Then
         mRenterType = RENTER_TYPE_CODE_B
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_C - 1 Then
         mRenterType = RENTER_TYPE_CODE_C
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_D - 1 Then
         mRenterType = RENTER_TYPE_CODE_D
      End If
   Else
      If cboRenterType.listindex = CONST_RENTER_TYPE_NULL Then
         mRenterType = ""
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_A Then
         mRenterType = RENTER_TYPE_CODE_A
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_B Then
         mRenterType = RENTER_TYPE_CODE_B
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_C Then
         mRenterType = RENTER_TYPE_CODE_C
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_D Then
         mRenterType = RENTER_TYPE_CODE_D
      End If
   End If

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cboRenterType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cboRenterType_LostFocus()
On Error GoTo ErrHandle

   If isNotShowAllOrg Then
      If cboRenterType.listindex = CONST_RENTER_TYPE_NULL Then
         mRenterType = ""
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_B - 1 Then
         mRenterType = RENTER_TYPE_CODE_B
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_C - 1 Then
         mRenterType = RENTER_TYPE_CODE_C
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_D - 1 Then
         mRenterType = RENTER_TYPE_CODE_D
      End If
   Else
      If cboRenterType.listindex = CONST_RENTER_TYPE_NULL Then
         mRenterType = ""
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_A Then
         mRenterType = RENTER_TYPE_CODE_A
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_B Then
         mRenterType = RENTER_TYPE_CODE_B
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_C Then
         mRenterType = RENTER_TYPE_CODE_C
      ElseIf cboRenterType.listindex = CONST_RENTER_TYPE_D Then
         mRenterType = RENTER_TYPE_CODE_D
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle

      If cboStatus.listindex = CONST_STATUS_NULL Then
         mStatus = ""
      ElseIf cboStatus.listindex = CONST_STATUS_Y Then
         mStatus = gSTATUS_OK
      ElseIf cboStatus.listindex = CONST_STATUS_N Then
         mStatus = gSTATUS_CANCEL
      End If

   Call ClearGrid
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

Private Sub cboStatus_LostFocus()
On Error GoTo ErrHandle

      If cboStatus.listindex = CONST_STATUS_NULL Then
         mStatus = ""
      ElseIf cboStatus.listindex = CONST_STATUS_Y Then
         mStatus = gSTATUS_OK
      ElseIf cboStatus.listindex = CONST_STATUS_N Then
         mStatus = gSTATUS_CANCEL
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If



 If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = True
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

'   For Each obj In Me
'      If TypeOf obj Is SmartTextBox Then
'         obj.Text = ""
'      End If
'      If TypeOf obj Is MaskEdBox Then
'         If obj.name = mskDohNo.name Then
'            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
'               obj.Text = gConstMachineFormat9
'            Else ' นอกเงินทุน
'               obj.Text = gConstMachineFormat8
'            End If
'         End If
'      End If
'   Next

   cboRenterType.listindex = 0
   txtRenterCode.Text = ""
   txtRenterTaxID.Text = ""
   txtRenterName.Text = ""
   cboStatus.listindex = 0
   
   mCArray.Clear
   mCGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If cboRenterType.Enabled Then cboRenterType.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Unload Me

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Load frmPreview
   Call CloneCGridArray(mCArray, tmpArray)
   Set mClsReport = New clsRptEMSS288

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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

   Call MycmdSearch_Click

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
Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then mCArray.Clear: mCGridEX.Rebind: GoTo BEFORE_EXIT
   'If Not LoadData Then mCArray.Clear: mCGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   Call LoadData
   cmdPrint.Enabled = True
   Frame3.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String
Dim i As Long
'Dim sFormat As String

   Validate_Data = False
   
'   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
'      sFormat = gConstMachineFormat9
'   Else 'นอกเงินทุน
'      sFormat = gConstMachineFormat8
'   End If
   
   If Trim$(cboRenterType.Text) = "" And Trim$(txtRenterCode.Text) = "" And cboStatus.Text = "" _
       And Trim$(txtRenterTaxID.Text) = "" And Trim$(txtRenterName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition, lblRenterType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboRenterType.Enabled Then cboRenterType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   
'   If Trim$(mskOrg(0).Text) = gConstOrgFormat And Trim$(mskOrg(1).Text) <> gConstOrgFormat Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If mskOrg(0).enabled Then mskOrg(0).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(txtFromEqTypeCode.Text) = "" And Trim$(txtToEqTypeCode.Text) <> "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(txtFromRentGroupCode.Text) = "" And Trim$(txtToRentGroupCode.Text) <> "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If txtFromRentGroupCode.enabled Then txtFromRentGroupCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'   If Trim$(mskFromOrgCode.Text) = gConstOrgFormat And Trim$(mskToOrgCode.Text) <> gConstOrgFormat Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblFrOwnOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI: If mskFromOrgCode.enabled Then mskFromOrgCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If

   
   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function





Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename

   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      txtToFile.Locked = True
      cmdToFile.Enabled = True
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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
   
   Set mCArray = New CgrdArray
   Set mCGridEX = New CGridEX
   Call InitForm_Style(Me, True, True, True)

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      isNotShowAllOrg = False
   Else 'นอกเงินทุน
      isNotShowAllOrg = True
   End If

   Call InitGrid
   Call initCombo

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long, lngRowCount As Long, lngColCount As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean

   Dim pSeqCount As String
   Dim pRenterType As String
   Dim pRenterCode As String
   Dim pRenterName As String
   Dim pRenterTaxID As String
   Dim pRenterAddr As String
   Dim pRenterPrv As String
   Dim pRenterPostCode As String
   Dim pRenterTel As String
   Dim pRenterFax As String
   
   Dim cls As clsPipeData

   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E2_SrhRentOrg", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_SrhRentOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_SrhRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   RowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT + 1) As String

   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT + 1, rcode) Then GoTo BEFORE_EXIT
      
   Call cls.SetValue(CONST_RENTER_TYPE + 1, "RENTER_TYPE_NAME")
   Call cls.SetValue(CONST_RENTER_CODE + 1, "RENTER_CODE")
   Call cls.SetValue(CONST_RENTER_NAME + 1, "RENTER_NAME")
   Call cls.SetValue(CONST_RENTER_TAX_ID + 1, "RENTER_TAX_ID")
   Call cls.SetValue(CONST_RENTER_ADDR + 1, "RENTER_ADDR")
   Call cls.SetValue(CONST_RENTER_PRV + 1, "RENTER_PRV")
   Call cls.SetValue(CONST_RENTER_POSTCODE + 1, "RENTER_POSTCODE")
   Call cls.SetValue(CONST_RENTER_TEL + 1, "RENTER_TEL")
   Call cls.SetValue(CONST_RENTER_FAX + 1, "RENTER_FAX")

   For i = 0 To RowCount - 1
      'Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      
      pSeqCount = i + 1
      pRenterType = cls.GetValue(CONST_RENTER_TYPE + 1)
      pRenterCode = cls.GetValue(CONST_RENTER_CODE + 1)
      pRenterName = cls.GetValue(CONST_RENTER_NAME + 1)
      pRenterTaxID = cls.GetValue(CONST_RENTER_TAX_ID + 1)
      pRenterAddr = cls.GetValue(CONST_RENTER_ADDR + 1)
      pRenterPrv = cls.GetValue(CONST_RENTER_PRV + 1)
      pRenterPostCode = cls.GetValue(CONST_RENTER_POSTCODE + 1)
      pRenterTel = cls.GetValue(CONST_RENTER_TEL + 1)
      pRenterFax = cls.GetValue(CONST_RENTER_FAX + 1)
   
      pData(0) = pSeqCount
      pData(CONST_RENTER_TYPE + 1) = pRenterType
      pData(CONST_RENTER_CODE + 1) = pRenterCode
      pData(CONST_RENTER_NAME + 1) = pRenterName
      pData(CONST_RENTER_TAX_ID + 1) = pRenterTaxID
      pData(CONST_RENTER_ADDR + 1) = pRenterAddr
      pData(CONST_RENTER_PRV + 1) = pRenterPrv
      pData(CONST_RENTER_POSTCODE + 1) = pRenterPostCode
      pData(CONST_RENTER_TEL + 1) = pRenterTel
      pData(CONST_RENTER_FAX + 1) = pRenterFax
      
      
      mCArray.Add pData
   Next i

   mCGridEX.Rebind

   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim pRenterType As String
   Dim pRenterCode As String
   Dim pRenterName As String
   Dim pRenterTaxID As String
   Dim pStatus As String
   
   AddVarData = False

   pRenterType = ""
   pRenterCode = ""
   pRenterName = ""
   pRenterTaxID = ""
   pStatus = ""
   
   If Trim$(cboRenterType.Text) <> "" Then pRenterType = mRenterType
   If Trim$(txtRenterCode.Text) <> "" Then pRenterCode = Trim$(txtRenterCode.Text)
   If Trim$(txtRenterName.Text) <> "" Then pRenterName = Trim$(txtRenterName.Text)
   If Trim$(txtRenterTaxID.Text) <> "" Then pRenterTaxID = Trim$(txtRenterTaxID.Text)
   If Trim$(cboStatus.Text) <> "" Then pStatus = mStatus
   
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If pRenterType <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_TYPE", pRenterType) Then GoTo BEFORE_EXIT
   End If
   If pRenterCode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", pRenterCode) Then GoTo BEFORE_EXIT
   End If
   If pRenterTaxID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID", pRenterTaxID) Then GoTo BEFORE_EXIT
   End If
   If pRenterName <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_FIRST_NAME", pRenterName) Then GoTo BEFORE_EXIT
   End If
   If pStatus <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", pStatus) Then GoTo BEFORE_EXIT
   End If
   
   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   cmdPrint.Enabled = False
   Frame3.Enabled = False
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtRenterName_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If


End Sub

Private Sub txtRenterTaxID_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterTaxID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
