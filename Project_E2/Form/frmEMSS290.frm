VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS290 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7365
   ClientLeft      =   420
   ClientTop       =   1230
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   ScaleHeight     =   7365
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   35
      Top             =   6570
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   34
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   30
      Top             =   6480
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   31
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   33
         Top             =   180
         Width           =   4155
         _extentx        =   7329
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":0000
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2325
      Left            =   120
      TabIndex        =   28
      Top             =   0
      Width           =   11505
      Begin VB.ComboBox cboDataType 
         Height          =   315
         ItemData        =   "frmEMSS290.frx":002C
         Left            =   2100
         List            =   "frmEMSS290.frx":002E
         TabIndex        =   23
         Top             =   1800
         Width           =   1600
      End
      Begin VB.ComboBox cboRentType 
         Height          =   315
         Left            =   6510
         TabIndex        =   25
         Top             =   1800
         Width           =   1200
      End
      Begin VB.CommandButton cmdEqType_id 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   3000
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1430
         Width           =   315
      End
      Begin VB.CommandButton cmdEqType_id 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   7410
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   1430
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2760
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1065
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   10005
         TabIndex        =   27
         Top             =   635
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   345
         Left            =   10005
         TabIndex        =   26
         Top             =   225
         Width           =   1335
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   7185
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1065
         Width           =   315
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   0
         Left            =   2100
         TabIndex        =   3
         Text            =   "Combo1"
         Top             =   700
         Width           =   1695
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   1
         Left            =   6510
         TabIndex        =   5
         Text            =   "Combo1"
         Top             =   700
         Width           =   1695
      End
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   0
         Left            =   3120
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1065
         Width           =   3090
         _extentx        =   5450
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":0030
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2100
         TabIndex        =   1
         Top             =   315
         Width           =   630
         _extentx        =   1111
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   4
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":005C
      End
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   0
         Left            =   2100
         TabIndex        =   7
         Top             =   1065
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   1
         Left            =   6510
         TabIndex        =   11
         Top             =   1065
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   1
         Left            =   7530
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1065
         Width           =   3090
         _extentx        =   5450
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":0088
      End
      Begin EMS.SmartTextBox txtEqType_code 
         Height          =   315
         Index           =   0
         Left            =   2100
         TabIndex        =   15
         Top             =   1430
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   2
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":00B4
      End
      Begin EMS.SmartTextBox txtEqType_name 
         Height          =   315
         Index           =   0
         Left            =   3360
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1430
         Width           =   2595
         _extentx        =   4577
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":00E0
      End
      Begin EMS.SmartTextBox txtEqType_code 
         Height          =   315
         Index           =   1
         Left            =   6510
         TabIndex        =   19
         Top             =   1425
         Width           =   855
         _extentx        =   1508
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   2
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":010C
      End
      Begin EMS.SmartTextBox txtEqType_name 
         Height          =   315
         Index           =   1
         Left            =   7770
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   1425
         Width           =   2775
         _extentx        =   4895
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0   'False
         locked          =   -1  'True
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmEMSS290.frx":0138
      End
      Begin VB.Label lblDataType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทข้อมูล"
         Height          =   195
         Left            =   1110
         TabIndex        =   22
         Top             =   1800
         Width           =   930
      End
      Begin VB.Label lblRentType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทค่าเช่า"
         Height          =   195
         Left            =   5460
         TabIndex        =   24
         Top             =   1800
         Width           =   990
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   0
         Left            =   840
         TabIndex        =   14
         Top             =   1430
         Width           =   1200
      End
      Begin VB.Label lblEqType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   6240
         TabIndex        =   18
         Top             =   1425
         Width           =   195
      End
      Begin VB.Label lblOwnOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   170
         TabIndex        =   6
         Top             =   1065
         Width           =   1860
      End
      Begin VB.Label lblBudgetYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1160
         TabIndex        =   0
         Top             =   315
         Width           =   915
      End
      Begin VB.Label lblOwnOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   315
         Index           =   1
         Left            =   6240
         TabIndex        =   10
         Top             =   1095
         Width           =   195
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   1635
         TabIndex        =   2
         Top             =   705
         Width           =   390
      End
      Begin VB.Label lblMonth 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   6255
         TabIndex        =   4
         Top             =   705
         Width           =   225
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3975
      Left            =   120
      TabIndex        =   29
      Top             =   2400
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   7011
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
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
      Column(1)       =   "frmEMSS290.frx":0164
      Column(2)       =   "frmEMSS290.frx":02CC
      Column(3)       =   "frmEMSS290.frx":0404
      Column(4)       =   "frmEMSS290.frx":0544
      Column(5)       =   "frmEMSS290.frx":067C
      Column(6)       =   "frmEMSS290.frx":07C0
      Column(7)       =   "frmEMSS290.frx":08F0
      Column(8)       =   "frmEMSS290.frx":0A34
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS290.frx":0B60
      FormatStyle(2)  =   "frmEMSS290.frx":0CBC
      FormatStyle(3)  =   "frmEMSS290.frx":0D6C
      FormatStyle(4)  =   "frmEMSS290.frx":0E20
      FormatStyle(5)  =   "frmEMSS290.frx":0EF8
      FormatStyle(6)  =   "frmEMSS290.frx":0FB0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS290.frx":1090
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7590
      Top             =   6570
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS290"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private Const MODULE_NAME = "frmEMSS290"
Private Const SCREEN_ID = "EMSS290"
Private Const TITLE_NAME = "สืบค้นค่าเช่าเครื่องจักรกล แยกตามศูนย์เครื่องจักรกลต้นสังกัด"

Private Const CONST_FROM = 0
Private Const CONST_TO = 1

Private Const CONST_COL_COUNT = 8 '10
Private Const CONST_COL_NUM = 0
Private Const CONST_COL_DOH_NO = 1
Private Const CONST_COL_OWNER_ORG_FULLCODE = 2
Private Const CONST_COL_OWNER_ORG_NAME = 3
Private Const CONST_COL_RENT_ORG_FULLCODE = 4
Private Const CONST_COL_RENTER_CODE = 5
Private Const CONST_COL_RENT_WCVOS = 6
Private Const CONST_COL_RENT_M = 7
'Private Const CONST_COL_RENT_TYPE = 8
'Private Const CONST_COL_REMARK = 9

Private Const CONST_FIELD_COUNT = 7 '9
Private Const CONST_FIELD_DOH_NO = 0
Private Const CONST_FIELD_OWNER_ORG_FULLCODE = 1
Private Const CONST_FIELD_OWNER_ORG_NAME = 2
Private Const CONST_FIELD_RENT_ORG_FULLCODE = 3
Private Const CONST_FIELD_RENTER_CODE = 4
Private Const CONST_FIELD_RENT_WCVOS = 5
Private Const CONST_FIELD_RENT_M = 6
'Private Const CONST_FIELD_RENT_TYPE = 7
'Private Const CONST_FIELD_FREE_NUM_DAY = 8

Private Const CONST_COMBO_DATA_TYPE_A = "A"
Private Const CONST_COMBO_DATA_TYPE_R = "R"
Private Const CONST_COMBO_DATA_TYPE_F = "F"
Private Const CONST_COMBO_DATA_TYPE_W = "W"
Private Const CONST_COMBO_DATA_TYPE_A_DESC = "ทั้งหมด"
Private Const CONST_COMBO_DATA_TYPE_R_DESC = "ให้บริการเช่า"
Private Const CONST_COMBO_DATA_TYPE_F_DESC = "ภาระกิจของเงินทุนฯ"
Private Const CONST_COMBO_DATA_TYPE_W_DESC = "รอการเช่า / ใช้"

Private mLock As clsLockUI
Private mGridEX As CGridEX
Private mArray As CgrdArray

Private mClsReport As clsReport
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private BUDGET_EQUIP_TYPE As String
Private mRentTypeCode As String

Private mRentType() As String
Private ColumnName() As String

Private Sub cboRentType_LostFocus()
On Error GoTo ErrHandle
Dim pRentType As Integer
   
   pRentType = 0

   pRentType = cboRentType.listindex

   If pRentType > 0 Then
      mRentTypeCode = mRentType(pRentType, 0)
   Else
      mRentTypeCode = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRentType_LostFocus")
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

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      
   Next
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If

   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI
   txtBudgetYear.SetFocus
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEqType_id_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtEqType_code(Index).Text = frm.gId
         txtEqType_name(Index).Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_id_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS229
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   
   Load frm
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg_code(Index).Text = Format_Org(sData)
      txtOrg_name(Index).Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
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
   
   Dim errCode As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Load frmPreview
   Call CloneCGridArray(mArray, tmpArray)
   Set mClsReport = New clsRptEMSS290
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   

   'If chkToFile.value Then
   '   Dim sFileName As String
   '   sFileName = Trim$(txtToFile.Text)
   '   If sFileName = "" Then
   '      Call MsgBox("กรุณาระบุ File ที่ต้องการบันทึก", vbOKOnly, "แจ้งเตือน")
   '      GoTo BEFORE_EXIT
   '   End If
      
   '   If Not ExportFile.ExportFile(sFileName, ColumnName, mArray) Then
   '      Call MsgBox("ไม่สามารถนำลง File ได้", vbOKOnly, "แจ้งเตือน")
   '      GoTo BEFORE_EXIT
   '   End If
      
   '   Call MsgBox("นำลง File เสร็จสิ้น", vbOKOnly, "แจ้งเตือน")
   '   chkToFile.value = False
   '   txtToFile.Text = ""
   'Else
   '   Call MsgBox("กรุณาระบุ File ที่ต้องการบันทึก", vbOKOnly, "แจ้งเตือน")
   'End If
   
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

   If Not Validate_Data Then mArray.Clear: mGridEX.Rebind: GoTo BEFORE_EXIT
   If Not LoadData Then mArray.Clear: mGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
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
   Validate_Data = False
   
   If Trim$(mskOrg_code(CONST_TO).Text) = gConstOrgFormat Then
      mskOrg_code(CONST_TO).Text = Trim$(mskOrg_code(CONST_FROM).Text)
   End If
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Len(txtBudgetYear.Text) < 4 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblBudgetYear.Caption, "จำนวนปีงบประมาณต้องมี 4 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboMonth(CONST_FROM).Text <> "" And cboMonth(CONST_TO).Text = "" Then
      cboMonth(CONST_TO).Text = cboMonth(CONST_FROM).Text
      cboMonth(CONST_TO).listindex = GetListIndexByText(cboMonth(CONST_FROM))
   End If
   
   If Trim$(cboMonth(CONST_FROM).Text) = "" And Trim$(cboMonth(CONST_TO).Text) <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMonth(CONST_FROM).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboMonth(CONST_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetListIndexByText(cboMonth(CONST_FROM)) > GetListIndexByText(cboMonth(CONST_TO)) Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblMonth(CONST_FROM).Caption, "ข้อมูลเดือนเริ่มต้นต้องไม่มากกว่าเดือนสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboMonth(CONST_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg_code(CONST_FROM).Text <> gConstOrgFormat Then
      If Len(txtOrg_name(CONST_FROM).Text) = 0 Then
         Call GetDataOrg(CONST_FROM)
      End If
   End If
   If mskOrg_code(CONST_TO).Text <> gConstOrgFormat Then
      If Len(txtOrg_name(CONST_TO).Text) = 0 Then
         Call GetDataOrg(CONST_TO)
      End If
   End If
   
   'If mskOrg_code(CONST_FROM).Text <> gConstOrgFormat Then
   '   Call MsgBox(GetMsg(Missing_Data, lblOwnOrg(CONST_FROM).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
   '   mskOrg_code(CONST_FROM).SetFocus
   '   GoTo BEFORE_EXIT
   'Else
   '   If Len(txtOrg_name(CONST_FROM).Text) = 0 Then
   '      Call GetDataOrg(CONST_FROM)
   '   End If
   'End If
   If mskOrg_code(CONST_TO).Text <> gConstOrgFormat Then
      If mskOrg_code(CONST_FROM).Text = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOwnOrg(CONST_FROM).Caption, vbNewLine & "กรุณาใส่ศูนย์ต้นสังกัดเริ่มต้นก่อนศูนย์ต้นสังกัดสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrg_code(CONST_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If mskOrg_code(CONST_FROM).Text <> gConstOrgFormat Then
      If Not Validate_MskOrgAddress(mskOrg_code(CONST_TO), False, lblOwnOrg(CONST_FROM).Caption) Then
         mLock.UnlockUI
         mskOrg_code(CONST_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtEqType_code(CONST_FROM).Text) <> "" Then
      If Not ValidateEqType(txtEqType_code(CONST_FROM), txtEqType_name(CONST_FROM), lblEqType(CONST_FROM).Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
      If Trim$(txtEqType_code(CONST_TO).Text) = "" Then
         txtEqType_code(CONST_TO).Text = txtEqType_code(CONST_FROM).Text
         If Not ValidateEqType(txtEqType_code(CONST_TO), txtEqType_name(CONST_TO), lblEqType(CONST_FROM).Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtEqType_code(CONST_TO).Text) <> "" Then
      If Not ValidateEqType(txtEqType_code(CONST_TO), txtEqType_name(CONST_TO), lblEqType(CONST_FROM).Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      If Trim$(txtEqType_code(CONST_FROM).Text) = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEqType(CONST_FROM).Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEqType_code(CONST_FROM).SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(Trim$(txtEqType_code(CONST_FROM).Text)) > val(Trim$(txtEqType_code(CONST_TO).Text)) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEqType(CONST_FROM).Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEqType_code(CONST_TO).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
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

Private Function GetDataOrg(Index As Long) As Boolean
On Error GoTo ErrHandle
   Dim sOrg_name As String
   Dim sORG_ID As String
   Dim sSERVICE_OPTION As String
      GetDataOrg = False
      
      If Not Validate_Org(mskOrg_code(Index), , lblOwnOrg(Index).Caption) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      sSERVICE_OPTION = "I"
      If Not LoadDataOrg(mskOrg_code(Index), lblOwnOrg(Index).Caption, sOrg_name, sORG_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_name(Index).Text = sOrg_name
      mskOrg_code(Index).tag = sORG_ID
      
      GetDataOrg = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataOrg")
   Err.Raise gErrhandler.LastErrNo, "GetDataOrg", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim i As Long
Dim lngRowCount As Long
Dim lngColCount As Long
Dim sData As String
Dim sTmp As String
Dim blnFlagOverLimitRows As Boolean
Dim cls As New clsPipeData

Dim pData() As String
Dim pDataReturn() As String
Dim pStartIdx() As Long
Dim pEof() As Boolean

   LoadData = False

   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc
   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_SrhRentEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   blnFlagOverLimitRows = False
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   lngRowCount = val(gSASc.SASDGetValue(rcode, row_count))
   lngColCount = val(gSASc.SASDGetValue(rcode, COL_COUNT))
   ReDim pDataReturn(lngColCount) As String
   ReDim pStartIdx(lngColCount) As Long
   ReDim pEof(lngColCount) As Boolean
   ReDim pData(CONST_COL_COUNT + 1) As String
   
   For i = 0 To lngColCount - 1
      pStartIdx(i) = 1
   Next i
   
   pDataReturn(CONST_FIELD_DOH_NO) = SASDGetValueForEMSS290(gSASc, rcode, "DOH_NO")
   pDataReturn(CONST_FIELD_OWNER_ORG_FULLCODE) = SASDGetValueForEMSS290(gSASc, rcode, "OWN_ORG_FULLCODE")
   pDataReturn(CONST_FIELD_OWNER_ORG_NAME) = SASDGetValueForEMSS290(gSASc, rcode, "OWN_ORG_NAME")
   pDataReturn(CONST_FIELD_RENT_ORG_FULLCODE) = SASDGetValueForEMSS290(gSASc, rcode, "RENT_ORG_FULLCODE")
   pDataReturn(CONST_FIELD_RENTER_CODE) = SASDGetValueForEMSS290(gSASc, rcode, "RENTER_CODE")
   pDataReturn(CONST_FIELD_RENT_WCVOS) = SASDGetValueForEMSS290(gSASc, rcode, "TOT_RENT_WCVOS")
   pDataReturn(CONST_FIELD_RENT_M) = SASDGetValueForEMSS290(gSASc, rcode, "TOT_RENT_M")
   'pDataReturn(CONST_FIELD_RENT_TYPE) = SASDGetValueForEMSS290(gSASc, rcode, "RENT_TYPE_NAME")
   'pDataReturn(CONST_FIELD_FREE_NUM_DAY) = SASDGetValueForEMSS290(gSASc, rcode, "FREE_NUM_DAY")
   
   For i = 0 To lngRowCount - 1
      pData(CONST_COL_NUM) = i + 1
      pData(CONST_COL_DOH_NO) = Format_Machine(GetParam(pDataReturn(CONST_FIELD_DOH_NO), pStartIdx(CONST_FIELD_DOH_NO), pEof(CONST_FIELD_DOH_NO)), True)
      pData(CONST_COL_OWNER_ORG_FULLCODE) = Format_OrgAddress(GetParam(pDataReturn(CONST_FIELD_OWNER_ORG_FULLCODE), pStartIdx(CONST_FIELD_OWNER_ORG_FULLCODE), pEof(CONST_FIELD_OWNER_ORG_FULLCODE)), True)
      pData(CONST_COL_OWNER_ORG_NAME) = GetParam(pDataReturn(CONST_FIELD_OWNER_ORG_NAME), pStartIdx(CONST_FIELD_OWNER_ORG_NAME), pEof(CONST_FIELD_OWNER_ORG_NAME))
      pData(CONST_COL_RENT_ORG_FULLCODE) = GetParam(pDataReturn(CONST_FIELD_RENT_ORG_FULLCODE), pStartIdx(CONST_FIELD_RENT_ORG_FULLCODE), pEof(CONST_FIELD_RENT_ORG_FULLCODE))
      If pData(CONST_COL_RENT_ORG_FULLCODE) <> "" Then
         pData(CONST_COL_RENT_ORG_FULLCODE) = Format_OrgAddress(pData(CONST_COL_RENT_ORG_FULLCODE), True)
      End If
      pData(CONST_COL_RENTER_CODE) = GetParam(pDataReturn(CONST_FIELD_RENTER_CODE), pStartIdx(CONST_FIELD_RENTER_CODE), pEof(CONST_FIELD_RENTER_CODE))
      pData(CONST_COL_RENT_WCVOS) = GetParam(pDataReturn(CONST_FIELD_RENT_WCVOS), pStartIdx(CONST_FIELD_RENT_WCVOS), pEof(CONST_FIELD_RENT_WCVOS))
      pData(CONST_COL_RENT_WCVOS) = Format_Number(pData(CONST_COL_RENT_WCVOS), 2, True)
      pData(CONST_COL_RENT_M) = GetParam(pDataReturn(CONST_FIELD_RENT_M), pStartIdx(CONST_FIELD_RENT_M), pEof(CONST_FIELD_RENT_M))
      pData(CONST_COL_RENT_M) = Format_Number(pData(CONST_COL_RENT_M), 2, True)
      'pData(CONST_COL_RENT_TYPE) = GetParam(pDataReturn(CONST_FIELD_RENT_TYPE), pStartIdx(CONST_FIELD_RENT_TYPE), pEof(CONST_FIELD_RENT_TYPE))
      'sTmp = GetParam(pDataReturn(CONST_FIELD_FREE_NUM_DAY), pStartIdx(CONST_FIELD_FREE_NUM_DAY), pEof(CONST_FIELD_FREE_NUM_DAY))
      'If val(sTmp) > 0 Then
      '   sTmp = "วันว่าง " & sTmp & " วัน"
      'Else
      '   sTmp = ""
      'End If
      'pData(CONST_COL_REMARK) = sTmp
      
      mArray.Add pData
   Next i

   mGridEX.Rebind
   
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
Dim pBudgetYear As String
Dim pBudgetEquipType As String
Dim pYearMonthFrom As String
Dim pYearMonthTo As String
Dim pOwnOrgCodeFrom As String
Dim pOwnOrgCodeTo As String
Dim pEqTypeCodeFrom As String
Dim pEqTypeCodeTo As String
Dim pDataType As String
Dim pRentTypeCode As String
Dim pTmp1 As String
Dim pTmp2 As String
   
   AddVarData = False
   
   pBudgetEquipType = ""
   pBudgetYear = ""
   pYearMonthFrom = ""
   pYearMonthTo = ""
   pOwnOrgCodeFrom = ""
   pOwnOrgCodeTo = ""
   pEqTypeCodeFrom = ""
   pEqTypeCodeTo = ""
   pDataType = ""
   pRentTypeCode = ""
   
   pBudgetEquipType = gCurrBudgetEquipType
   pBudgetYear = Trim$(txtBudgetYear.Text)
   Call GetIndexOfCboBudgetMonth(cboMonth(CONST_FROM), pYearMonthFrom)
   Call GetIndexOfCboBudgetMonth(cboMonth(CONST_TO), pYearMonthTo)

   If val(pYearMonthFrom) > 9 Then
      pYearMonthFrom = val(pBudgetYear) - 1 & pYearMonthFrom
   ElseIf pYearMonthFrom <> "" Then
      pYearMonthFrom = pBudgetYear & pYearMonthFrom
   End If
   If val(pYearMonthTo) > 9 Then
      pYearMonthTo = val(pBudgetYear) - 1 & pYearMonthTo
   ElseIf pYearMonthTo <> "" Then
      pYearMonthTo = pBudgetYear & pYearMonthTo
   End If
   
   If Trim$(mskOrg_code(CONST_FROM).Text) <> gConstOrgFormat Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(Trim$(mskOrg_code(0).Text), 1, 3)
      pTmp2 = Mid$(Trim$(mskOrg_code(0).Text), 5, 2)
      pOwnOrgCodeFrom = pTmp1 & pTmp2
   End If
   
   If Trim$(mskOrg_code(CONST_TO).Text) <> gConstOrgFormat Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(Trim$(mskOrg_code(1).Text), 1, 3)
      pTmp2 = Mid$(Trim$(mskOrg_code(1).Text), 5, 2)
      pOwnOrgCodeTo = pTmp1 & pTmp2
   End If
   
   If Trim$(txtEqType_code(CONST_FROM).Text) <> "" Then pEqTypeCodeFrom = Trim$(txtEqType_code(CONST_FROM).Text)
   If Trim$(txtEqType_code(CONST_TO).Text) <> "" Then pEqTypeCodeTo = Trim$(txtEqType_code(CONST_TO).Text)
   
   If Trim$(cboDataType.Text) <> "" Then pDataType = GetDataTypeCode(cboDataType)
   
   If Trim$(cboRentType.Text) <> "" Then pRentTypeCode = mRentTypeCode
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_FR", pYearMonthFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_TO", pYearMonthTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OWNER_ORG_FR", pOwnOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OWNER_ORG_TO", pOwnOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQUIP_TYPE_FR", pEqTypeCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQUIP_TYPE_TO", pEqTypeCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DATA_TYPE", pDataType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE", pRentTypeCode) Then GoTo BEFORE_EXIT
   
   AddVarData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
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
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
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
   
   Call InitGrid
   Call initCombo
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = True
   txtToFile.Locked = True
   chkToFile.value = False
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS290 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initCombo()
On Error GoTo ErrHandle
Dim cbo As ComboBox

   If Not LoadDataCbo_RentType(cboRentType, mRentType(), True, True) Then GoTo BEFORE_EXIT
   
   For Each cbo In Me.cboMonth
      Call LoadComboBudgetMonth(cbo)
   Next cbo
   
   If Not InitComboDataType(cboDataType) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Public Function InitComboDataType(ByRef cbo As ComboBox) As Boolean
On Error GoTo ErrHandle
   InitComboDataType = False

   cbo.Clear
   cbo.AddItem CONST_COMBO_DATA_TYPE_A_DESC
   cbo.AddItem CONST_COMBO_DATA_TYPE_R_DESC
   cbo.AddItem CONST_COMBO_DATA_TYPE_F_DESC
   cbo.AddItem CONST_COMBO_DATA_TYPE_W_DESC

   InitComboDataType = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboDataType")
   Err.Raise gErrhandler.LastErrNo, "InitComboDataType", gErrhandler.LastErrMsg
End Function

Public Function GetDataTypeCode(cbo As ComboBox) As String
On Error GoTo ErrHandle
   GetDataTypeCode = ""

   Select Case cbo.Text
      Case CONST_COMBO_DATA_TYPE_A_DESC: GetDataTypeCode = CONST_COMBO_DATA_TYPE_A
      Case CONST_COMBO_DATA_TYPE_R_DESC: GetDataTypeCode = CONST_COMBO_DATA_TYPE_R
      Case CONST_COMBO_DATA_TYPE_F_DESC: GetDataTypeCode = CONST_COMBO_DATA_TYPE_F
      Case CONST_COMBO_DATA_TYPE_W_DESC: GetDataTypeCode = CONST_COMBO_DATA_TYPE_W
      Case Else: GetDataTypeCode = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetDataTypeCode", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim i As Integer

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call Grid_Init_Default(GridEX1, False, True, True)
   ReDim ColumnName(CONST_COL_COUNT) As String
        
   ColumnName(CONST_COL_NUM) = "ลำดับที่"  '0
   ColumnName(CONST_COL_DOH_NO) = "หมายเลขเครื่องจักร"  '1
   ColumnName(CONST_COL_OWNER_ORG_FULLCODE) = "รหัสต้นสังกัด"  '2
   ColumnName(CONST_COL_OWNER_ORG_NAME) = "ชื่อต้นสังกัด"  '3
   ColumnName(CONST_COL_RENT_ORG_FULLCODE) = "รหัสผู้ให้เช่า"  '4
   ColumnName(CONST_COL_RENTER_CODE) = "รหัสผู้เช่า" '5
   ColumnName(CONST_COL_RENT_WCVOS) = "ค่าเช่า W,C,V,O,S"  '6
   ColumnName(CONST_COL_RENT_M) = "ค่าเช่า M"  '7
   'ColumnName(CONST_COL_RENT_TYPE) = "ประเภทค่าเช่า"  '8
   'ColumnName(CONST_COL_REMARK) = "หมายเหตุ" '9

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_NUM), 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_DOH_NO), 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_OWNER_ORG_FULLCODE), 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_OWNER_ORG_NAME), 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_RENT_ORG_FULLCODE), 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_RENTER_CODE), 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_RENT_WCVOS), 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_RENT_M), 6, jgexAlignRight)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_RENT_TYPE), 5, jgexAlignCenter)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, ColumnName(CONST_COL_REMARK), 7, jgexAlignLeft)

   
   m_TotalWidth = 50
   Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
   Call mArray.init(CONST_COL_COUNT + 1)
   Call mGridEX.InitObject(GridEX1, mArray, , False)
   Call mGridEX.Rebind
   
   GridEX1.Columns(CONST_COL_NUM + 1).Width = 795
   GridEX1.Columns(CONST_COL_DOH_NO + 1).Width = 1995
   GridEX1.Columns(CONST_COL_OWNER_ORG_FULLCODE + 1).Width = 1005
   GridEX1.Columns(CONST_COL_OWNER_ORG_NAME + 1).Width = 3000
   GridEX1.Columns(CONST_COL_RENT_ORG_FULLCODE + 1).Width = 1005
   GridEX1.Columns(CONST_COL_RENTER_CODE + 1).Width = 1005
   GridEX1.Columns(CONST_COL_RENT_WCVOS + 1).Width = 1500
   GridEX1.Columns(CONST_COL_RENT_M + 1).Width = 1500
   'GridEX1.Columns(CONST_COL_RENT_TYPE + 1).Width = 1500
   'GridEX1.Columns(CONST_COL_REMARK + 1).Width = 2000
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrg_code_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg_name(Index).Text = ""
   
   mArray.Clear
   mGridEX.Rebind
   
   cmdPrint.Enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg_code(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sOrg_name As String
   Dim sORG_ID As String
   Dim lblDesc As String

   lblDesc = lblOwnOrg(Index).Caption
   If mskOrg_code(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg_code(Index), , lblDesc) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code(Index), lblDesc, sOrg_name, sORG_ID) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_name(Index).Text = sOrg_name
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_code_Change(Index As Integer)
On Error GoTo ErrHandle

   txtEqType_name(Index).Text = ""
   
   mArray.Clear
   mGridEX.Rebind
   
   cmdPrint.Enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.Enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_code_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEqType_code(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_code_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEqType_code(Index).Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEqType(txtEqType_code(Index), txtEqType_name(Index), lblEqType(Index).Caption) Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqType(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEqType = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEqType(txt.Text, sName, sDetail) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEqType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqType")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqType", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEqType(ByRef sEng_id As String, sName As String, ByVal sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

   LoadDataEqType = False
   
   sID = Trim$(sEng_id)

   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEqType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEqType")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEqType", gErrhandler.LastErrMsg
End Function
