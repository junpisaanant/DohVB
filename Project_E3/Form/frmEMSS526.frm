VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS526 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6690
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10410
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6690
   ScaleWidth      =   10410
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   7770
      TabIndex        =   8
      Top             =   6240
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9120
      TabIndex        =   9
      Top             =   6240
      Width           =   1230
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ข้อมูลหลังการปรับปรุง"
      Height          =   1110
      Left            =   60
      TabIndex        =   10
      Top             =   5100
      Width           =   10275
      Begin EMS.SmartTextBox txtDevalueAccO 
         Height          =   315
         Left            =   1110
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   660
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPostAccDiff 
         Height          =   315
         Left            =   2820
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   270
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtAssetNetValueO 
         Height          =   315
         Left            =   6870
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   660
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtDeprecValueO 
         Height          =   315
         Left            =   6870
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   270
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtAssetNetValueN 
         Height          =   315
         Left            =   8580
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   660
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtDeprecValueN 
         Height          =   315
         Left            =   8580
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   270
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtDevalueAccN 
         Height          =   315
         Left            =   2820
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   660
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "=>"
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8340
         TabIndex        =   17
         Top             =   690
         Width           =   195
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "=>"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2580
         TabIndex        =   16
         Top             =   690
         Width           =   195
      End
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "=>"
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   8340
         TabIndex        =   15
         Top             =   330
         Width           =   195
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าเสื่อมสะสม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   14
         Top             =   690
         Width           =   900
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ส่วนต่างค่าเสื่อมราคาที่ลงบัญชีแล้ว"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   13
         Top             =   300
         Width           =   2355
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าเสื่อมราคาสินทรัพย์รายเดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4590
         TabIndex        =   12
         Top             =   300
         Width           =   2175
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "มูลค่าสุทธิ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6105
         TabIndex        =   11
         Top             =   690
         Width           =   660
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4965
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8758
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
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS526.frx":0000
      FormatStyle(2)  =   "frmEMSS526.frx":015C
      FormatStyle(3)  =   "frmEMSS526.frx":020C
      FormatStyle(4)  =   "frmEMSS526.frx":02C0
      FormatStyle(5)  =   "frmEMSS526.frx":0398
      FormatStyle(6)  =   "frmEMSS526.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS526.frx":0530
   End
End
Attribute VB_Name = "frmEMSS526"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const TITLE_NAME = "ยืนยันการส่งข้อมูลปรับสภาพ"
Private Const MODULE_NAME = "frmEMSS526"
Private Const SCREEN_ID = "EMSS526"
Private mArray As CGrdArray
Private mGridEX As CGridEX
Private mLock As clsLockUI
Private m_Cancel As Boolean
Private Const CONST_COL_COUNT = 11
Private Const CONST_COL_SEQ = 0
Private Const BUDGET_YEAR = 1
Private Const MONTH = 2
Private Const DEPREC_VALUE_O = 3
Private Const DEPREC_VALUE_N = 4
Private Const DEPREC_ACCR_O = 5
Private Const DEPREC_ACCR_N = 6
Private Const ASSET_NET_VALUE_O = 7
Private Const ASSET_NET_VALUE_N = 8
Private Const POST_ACC_FLAG = 9
Private Const RECORD_STATUS = 10
Private FirstNewAccRow As Long
Private BUDGET_EQUIP_TYPE As String
Private mOrgId As String
Private mADJID As String
Private mADJYYYYMM As String

Private mDocSTATUS As String
Private mPermConfirm As Boolean

Public Property Get ADJYYYYMM() As String
      ADJYYYYMM = mADJYYYYMM
End Property
Public Property Get Cancel() As Boolean
      Cancel = m_Cancel
End Property
Public Property Get ADJ_ID() As String
      ADJ_ID = mADJID
End Property

Public Property Let ADJ_ID(value As String)
      mADJID = value
End Property

Public Property Let PermConfirm(value As Boolean)
      mPermConfirm = value
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Dim fmtCon As JSFmtCondition

   Call modUtil.Grid_Init_Default(grdData, False, True, False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อม เดิม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อม ใหม่", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมสะสม เดิม", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมสะสม ใหม่", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าสุทธิ เดิม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าสุทธิ ใหม่", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการลงบัญชี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RECORD_STATUS", 3, jgexAlignCenter, , , False)
   
   m_TotalWidth = 33

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 0)
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , False)

'''   grdData.Columns(CONST_COL_SEQ + 1).Width = 615
'''   grdData.Columns(BUDGET_YEAR + 1).Width = 1185
'''   grdData.Columns(month + 1).Width = 795
'''   grdData.Columns(DEPREC_VALUE_O + 1).Width = 1665
'''   grdData.Columns(DEPREC_ACCR_O + 1).Width = 1680
'''   grdData.Columns(ASSET_NET_VALUE_O + 1).Width = 1755
'''   grdData.Columns(POST_ACC_FLAG + 1).Width = 1995

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False

   Set fmtCon = grdData.FmtConditions.Add(RECORD_STATUS + 1, jgexEqual, "N")
   fmtCon.FormatStyle.ForeColor = vbBlue

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = False
   If Not LoadData("2") Then GoTo BEFORE_EXIT
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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

   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CGrdArray

   cmdChoose.Enabled = False
   Call initGrid
   Call LoadData("1")
   m_Cancel = True
   BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code

   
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


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function LoadData(serviceOption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sDocNo As String, sDocNo_like As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sDeprecValueO As String
Dim sDeprecValueN As String
Dim sDeprecAccrO As String
Dim sDeprecAccrN As String
Dim sAssetNetValueO As String
Dim sAssetNetValueN As String
Dim sPostAccDiff As String
Dim sHavePostAcc As Boolean
Dim cls As clsPipeData
Dim i As Long
   LoadData = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ADJ_OVERHAUL_ID", mADJID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E5_ConfAdjOverhaul", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   If serviceOption = "1" Then
      mArray.Clear
      If Not SASDShow_Return_Get(gSASc, rcode, pCode) Then
         If pCode = RET_DATA_NOT_FOUND Then Me.Hide
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
      Me.Hide
      GoTo BEFORE_EXIT
   End If
   

'8.    M  ADJ_YYYYMM

   mDocSTATUS = SASDGetValue(gSASc, rcode, "DOC_STATUS")

   sDeprecValueO = Format_Number(SASDGetValue(gSASc, rcode, "D_DEPREC_VALUE_O"))
   sDeprecValueN = Format_Number(SASDGetValue(gSASc, rcode, "D_DEPREC_VALUE_N"))
   sDeprecAccrO = Format_Number(SASDGetValue(gSASc, rcode, "D_DEPREC_ACCR_O"))
   sDeprecAccrN = Format_Number(SASDGetValue(gSASc, rcode, "D_DEPREC_ACCR_N"))
   sAssetNetValueO = Format_Number(SASDGetValue(gSASc, rcode, "D_ASSET_NET_VALUE_O"))
   sAssetNetValueN = Format_Number(SASDGetValue(gSASc, rcode, "D_ASSET_NET_VALUE_N"))
   sPostAccDiff = Format_Number(SASDGetValue(gSASc, rcode, "POST_ACC_DIFF"))
   sHavePostAcc = False
   
   
   'Output Data
   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(MONTH, "MONTH")
   Call cls.SetValue(DEPREC_VALUE_O, "DEPREC_VALUE_O")
   Call cls.SetValue(DEPREC_VALUE_N, "DEPREC_VALUE_N")
   Call cls.SetValue(DEPREC_ACCR_O, "DEPREC_ACCR_O")
   Call cls.SetValue(DEPREC_ACCR_N, "DEPREC_ACCR_N")
   Call cls.SetValue(ASSET_NET_VALUE_O, "ASSET_NET_VALUE_O")
   Call cls.SetValue(ASSET_NET_VALUE_N, "ASSET_NET_VALUE_N")
   Call cls.SetValue(POST_ACC_FLAG, "POST_ACC_FLAG")
   Call cls.SetValue(RECORD_STATUS, "RECORD_STATUS")
                        
   ReDim pData(CONST_COL_COUNT - 1) As String

   FirstNewAccRow = -1
   For i = 0 To RowCount - 1
      pData(CONST_COL_SEQ) = i + 1
      pData(BUDGET_YEAR) = cls.GetValue(BUDGET_YEAR)
      pData(MONTH) = cls.GetValue(MONTH)
      pData(DEPREC_VALUE_O) = Format_Number(cls.GetValue(DEPREC_VALUE_O))
      pData(DEPREC_VALUE_N) = Format_Number(cls.GetValue(DEPREC_VALUE_N))
      pData(DEPREC_ACCR_O) = Format_Number(cls.GetValue(DEPREC_ACCR_O))
      pData(DEPREC_ACCR_N) = Format_Number(cls.GetValue(DEPREC_ACCR_N))
      pData(ASSET_NET_VALUE_O) = Format_Number(cls.GetValue(ASSET_NET_VALUE_O))
      pData(ASSET_NET_VALUE_N) = Format_Number(cls.GetValue(ASSET_NET_VALUE_N))
      pData(POST_ACC_FLAG) = cls.GetValue(POST_ACC_FLAG)
       
      If pData(POST_ACC_FLAG) = POST_ACC_FLAG_N Then
         pData(POST_ACC_FLAG) = POST_ACC_FLAG_N_DESC
      Else
         pData(POST_ACC_FLAG) = POST_ACC_FLAG_Y_DESC
         sHavePostAcc = True
      End If
      
      pData(RECORD_STATUS) = cls.GetValue(RECORD_STATUS)
      
      If pData(RECORD_STATUS) = "N" Then
         If FirstNewAccRow = -1 Then
            FirstNewAccRow = i
         End If
      End If
      
      mArray.Add pData
   Next i
   
   txtDeprecValueO.Text = sDeprecValueO
   txtDeprecValueN.Text = sDeprecValueN
   txtDevalueAccO.Text = sDeprecAccrO
   txtDevalueAccN.Text = sDeprecAccrN
   txtAssetNetValueO.Text = sAssetNetValueO
   txtAssetNetValueN.Text = sAssetNetValueN
   If sHavePostAcc Then
      txtPostAccDiff.Text = sPostAccDiff
   Else
      txtPostAccDiff.Text = ""
   End If
   
   mGridEX.Rebind
'   Call FillDetailData
   
   cmdChoose.Enabled = mPermConfirm And (mDocSTATUS = ADJ_DOC_STATUS_O)
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   Call FillDetailData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillDetailData()
On Error GoTo ErrHandle
   
   If Not mArray Is Nothing Then
      If grdData.row > 0 And mArray.ItemCount > 0 Then
         txtDeprecValueO.Text = Format_Number(mArray.data(grdData.row, DEPREC_VALUE_O))
         txtDeprecValueN.Text = Format_Number(mArray.data(grdData.row, DEPREC_VALUE_N))
         txtDevalueAccO.Text = Format_Number(mArray.data(grdData.row, DEPREC_ACCR_O))
         txtDevalueAccN.Text = Format_Number(mArray.data(grdData.row, DEPREC_ACCR_N))
         txtAssetNetValueO.Text = Format_Number(mArray.data(grdData.row, ASSET_NET_VALUE_O))
         txtAssetNetValueN.Text = Format_Number(mArray.data(grdData.row, ASSET_NET_VALUE_N))
         If mArray.data(grdData.row, POST_ACC_FLAG) = POST_ACC_FLAG_Y_DESC Then
            txtPostAccDiff.Text = Format_Number(val(UnFormat_Number(mArray.data(grdData.row, DEPREC_VALUE_N))) - val(UnFormat_Number(mArray.data(grdData.row, DEPREC_VALUE_O))))
         Else
            txtPostAccDiff.Text = ""
         End If
      Else
         txtDeprecValueO.Text = ""
         txtDeprecValueN.Text = ""
         txtDevalueAccO.Text = ""
         txtDevalueAccN.Text = ""
         txtAssetNetValueO.Text = ""
         txtAssetNetValueN.Text = ""
         txtPostAccDiff.Text = ""
      End If
   Else
      txtDeprecValueO.Text = ""
      txtDeprecValueN.Text = ""
      txtDevalueAccO.Text = ""
      txtDevalueAccN.Text = ""
      txtAssetNetValueO.Text = ""
      txtAssetNetValueN.Text = ""
      txtPostAccDiff.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetailData")
   err.Raise gErrhandler.LastErrNo, "FillDetailData", gErrhandler.LastErrMsg
End Sub
