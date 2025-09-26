VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS177_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10530
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   10530
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   120
      TabIndex        =   6
      Top             =   4920
      Width           =   10335
      Begin EMS.SmartTextBox txtAssetNetValue 
         Height          =   315
         Left            =   6150
         TabIndex        =   10
         Top             =   600
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtTotal 
         Height          =   315
         Left            =   2040
         TabIndex        =   11
         Top             =   240
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtDeprecAccr 
         Height          =   315
         Left            =   2040
         TabIndex        =   12
         Top             =   600
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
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
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   255
         Left            =   7950
         TabIndex        =   15
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label6 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         Height          =   255
         Left            =   3990
         TabIndex        =   14
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label5 
         BackColor       =   &H00FFFFFF&
         Caption         =   "คัน / เครื่อง"
         Height          =   255
         Left            =   3990
         TabIndex        =   13
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label lblAssetNetValue 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "มูลค่าสุทธิรวม"
         Height          =   255
         Left            =   4260
         TabIndex        =   9
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label lblDeprecAccr 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าเสื่อม ณ ปี"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนรวม"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   10335
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3600
         TabIndex        =   5
         Top             =   240
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   556
         BackColor       =   12632256
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   50
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "สำนักเครื่องกลและสื่อสาร"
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   2760
         TabIndex        =   4
         Top             =   240
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   2
         BackColor       =   12632256
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label lblLabel1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   255
         Left            =   960
         TabIndex        =   3
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9240
      TabIndex        =   0
      Top             =   6120
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3945
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   10245
      _ExtentX        =   18071
      _ExtentY        =   6959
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS177_3.frx":0000
      FormatStyle(2)  =   "frmEMSS177_3.frx":015C
      FormatStyle(3)  =   "frmEMSS177_3.frx":020C
      FormatStyle(4)  =   "frmEMSS177_3.frx":02C0
      FormatStyle(5)  =   "frmEMSS177_3.frx":0398
      FormatStyle(6)  =   "frmEMSS177_3.frx":0450
      FormatStyle(7)  =   "frmEMSS177_3.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS177_3.frx":0550
   End
End
Attribute VB_Name = "frmEMSS177_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const TITLE_NAME = "เครื่องจักรกลในสังกัด"
Private Const MODULE_NAME = "frmEMSS177_3"
Private Const SCREEN_ID = "EMSS177_3"

Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_EQ_FRAME_GRP_NAME = 1
Private Const CONST_EQ_TYPE_CODE = 2
Private Const CONST_RENT_GROUP_NAME = 3
Private Const CONST_CNT_FRAME = 4
Private Const CONST_CNT_HAS = 5
Private Const CONST_CNT_LT_1 = 6
Private Const CONST_CNT_1_1_5 = 7
Private Const CONST_CNT_1_5_2 = 8
Private Const CONST_CNT_GT_2 = 9
Private Const CONST_CNT_DEPREC_ACCR = 10
Private Const CONST_CNT_ASSET_NET_VALUE = 11
Private Const CONST_RECORD_TYPE = 12
Private Const CONST_RENT_GROUP_CODE = 13
Private Const CONST_COL_COUNT = 14

' *** Const For Service C ***
Private Const CONST_SER_EQ_TYPE_CODE = 0
Private Const CONST_SER_EQ_TYPE_NAME = 1
Private Const CONST_SER_RENT_GROUP_CODE = 2
Private Const CONST_SER_RENT_GROUP_NAME = 3
Private Const CONST_SER_CNT_FRAME = 4
Private Const CONST_SER_CNT_HAS = 5
Private Const CONST_SER_CNT_LT_1 = 6
Private Const CONST_SER_CNT_1_1_5 = 7
Private Const CONST_SER_CNT_1_5_2 = 8
Private Const CONST_SER_CNT_GT_2 = 9
Private Const CONST_SER_DEPREC_ACCR = 10
Private Const CONST_SER_ASSET_NET_VALUE = 11
Private Const CONST_SER_EQ_FRAME_GRP_NAME = 12
Private Const CONST_SER_RECORD_TYPE = 13
Private Const CONST_SER_COL_COUNT = 14

Private mBudgetYear As String
Private mOrgId As String
Private mTotalCntHas As Double
Private mTotalDeprecAccr As Double
Private mTotalAssetNetValue As Double

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mLock As clsLockUI
Private m_Cancel As Boolean

Public Property Let gBUDGET_YEAR(pData As String)
   mBudgetYear = pData
End Property

Public Property Let gORG_ID(pData As String)
   mOrgId = pData
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   'Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Call initGrid
   If LoadData Then
      Call FillData
   End If
   
   txtOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   lblDeprecAccr.Caption = lblDeprecAccr.Caption & val(mBudgetYear)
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

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim fmtCon As JSFmtCondition
   Dim fmtCon2 As JSFmtCondition
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn

   Dim m_TotalWidth As Long

   Call modUtil.Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มกรอบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มเครื่องจักรกล", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนกรอบ", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่มี", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ไม่เกิน 1 เท่า", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "1-1.5 เท่า ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "1.5-2 เท่า ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มากกว่า 2 เท่า ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมสะสม (บาท)", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าสุทธิ(บาท)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RECORD_TYPE", 0, jgexAlignRight, , , False)
   m_TotalWidth = 26

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 0)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   grdData.Columns(1).Width = 795
   grdData.Columns(2).Width = 1335
   grdData.Columns(3).Width = 1335
   grdData.Columns(4).Width = 3500
   grdData.Columns(5).Width = 1200
   grdData.Columns(6).Width = 1200
   grdData.Columns(7).Width = 1200
   grdData.Columns(8).Width = 1200
   grdData.Columns(9).Width = 1200
   grdData.Columns(10).Width = 1200
   grdData.Columns(11).Width = 1650
   grdData.Columns(12).Width = 1650


      
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = False
'   grdData.FrozenColumns = 3

   Set fmtCon = grdData.FmtConditions.Add(CONST_RECORD_TYPE + 1, jgexEqual, "2")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True
   
   Set fmtCon = grdData.FmtConditions.Add(CONST_RECORD_TYPE + 1, jgexEqual, "3")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.ForeColor = vbRed
   fmtCon.FormatStyle.FontBold = True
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
    m_Cancel = False
      Unload Me
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   m_Cancel = True
   Unload Me
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim pCode As String
   Dim rowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim lngSum() As Double
   Dim lngTotalSum() As Double
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim oldGepName As String
   Dim oldRentCode As String
   Dim count As Long
   Dim pTmpCntHas As String
   Dim pTmpDeprecAccr As String
   Dim pTmpAssetNetValue As String

   LoadData = False

   mCArray.Clear

   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   'Call Service
   If Not CallService(gSaSc, "E1_LstEquipInOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "เครื่องจักรกลในสังกัด") Then GoTo BEFORE_EXIT

' ********** Get ข้อมูลชุดเครื่องจักรกล (สำหรับแสดงส่วนของ header ในตาราง)**********
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   rowCount = val(sData)

   If rowCount < 1 Then GoTo BEFORE_EXIT

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, CONST_SER_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_SER_EQ_FRAME_GRP_NAME, "EQ_FRAME_GRP_NAME")
   Call cls.SetValue(CONST_SER_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_SER_RECORD_TYPE, "RECORD_TYPE")
   Call cls.SetValue(CONST_SER_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(CONST_SER_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_SER_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(CONST_SER_CNT_FRAME, "CNT_FRAME")
   Call cls.SetValue(CONST_SER_CNT_HAS, "CNT_HAS")
   Call cls.SetValue(CONST_SER_CNT_LT_1, "CNT_LT_1")
   Call cls.SetValue(CONST_SER_CNT_1_1_5, "CNT_1_1_5")
   Call cls.SetValue(CONST_SER_CNT_1_5_2, "CNT_1_5_2")
   Call cls.SetValue(CONST_SER_CNT_GT_2, "CNT_GT_2")
   Call cls.SetValue(CONST_SER_DEPREC_ACCR, "DEPREC_VALUE")
   Call cls.SetValue(CONST_SER_ASSET_NET_VALUE, "ASSET_NET_VALUE")
   
   
   ReDim lngTotalSum(CONST_SER_COL_COUNT - 1) As Double
   ReDim lngSum(CONST_SER_COL_COUNT - 1) As Double
   ReDim pData(CONST_SER_COL_COUNT - 1) As String
   count = 1
   For i = 1 To rowCount
      
      pData(CONST_SEQ_NUMBER) = count
      pData(CONST_EQ_TYPE_CODE) = cls.GetValue(CONST_SER_EQ_TYPE_CODE)
      pData(CONST_RENT_GROUP_CODE) = cls.GetValue(CONST_SER_RENT_GROUP_CODE)
      pData(CONST_RECORD_TYPE) = cls.GetValue(CONST_SER_RECORD_TYPE)
      pData(CONST_EQ_FRAME_GRP_NAME) = cls.GetValue(CONST_SER_EQ_FRAME_GRP_NAME)
      pData(CONST_EQ_TYPE_CODE) = pData(CONST_EQ_TYPE_CODE) & "-" & pData(CONST_RENT_GROUP_CODE)
      
      
      If (oldGepName <> pData(CONST_EQ_FRAME_GRP_NAME) And pData(CONST_RECORD_TYPE) = "1") Or pData(CONST_EQ_FRAME_GRP_NAME) = "" Then
         count = count + 1
         oldGepName = pData(CONST_EQ_FRAME_GRP_NAME)
      Else
         pData(CONST_SEQ_NUMBER) = ""
         If pData(CONST_RECORD_TYPE) = "1" Then pData(CONST_EQ_FRAME_GRP_NAME) = ""
      End If
      
      
      
      
      pData(CONST_RENT_GROUP_NAME) = cls.GetValue(CONST_SER_RENT_GROUP_NAME)
      pData(CONST_CNT_FRAME) = FormatNumberEx(cls.GetValue(CONST_SER_CNT_FRAME), 0)
      pTmpCntHas = cls.GetValue(CONST_SER_CNT_HAS)
      
      If pTmpCntHas = "" Then pTmpCntHas = "0"
      
      pData(CONST_CNT_HAS) = Format_Number(pTmpCntHas, 0)
      pData(CONST_CNT_LT_1) = Format_Number(cls.GetValue(CONST_SER_CNT_LT_1), 0)
      pData(CONST_CNT_1_1_5) = Format_Number(cls.GetValue(CONST_SER_CNT_1_1_5), 0)
      pData(CONST_CNT_1_5_2) = Format_Number(cls.GetValue(CONST_SER_CNT_1_5_2), 0)
      pData(CONST_CNT_GT_2) = Format_Number(cls.GetValue(CONST_SER_CNT_GT_2), 0)
      pTmpDeprecAccr = Format_Number(cls.GetValue(CONST_SER_DEPREC_ACCR))
      If pTmpDeprecAccr = "" Then pTmpDeprecAccr = "0"
      pData(CONST_CNT_DEPREC_ACCR) = MyFormat_number(CStr(pTmpDeprecAccr))
      pTmpAssetNetValue = cls.GetValue(CONST_SER_ASSET_NET_VALUE)
      If pTmpAssetNetValue = "" Then pTmpAssetNetValue = "0"
      pData(CONST_CNT_ASSET_NET_VALUE) = MyFormat_number(CStr(pTmpAssetNetValue))
      
      
      lngSum(CONST_CNT_HAS) = lngSum(CONST_CNT_HAS) + ToDbl(pTmpCntHas)
      lngSum(CONST_CNT_LT_1) = ToDbl(pData(CONST_CNT_LT_1)) + lngSum(CONST_CNT_LT_1)
      lngSum(CONST_CNT_1_1_5) = ToDbl(pData(CONST_CNT_1_1_5)) + lngSum(CONST_CNT_1_1_5)
      lngSum(CONST_CNT_1_5_2) = ToDbl(pData(CONST_CNT_1_5_2)) + lngSum(CONST_CNT_1_5_2)
      lngSum(CONST_CNT_GT_2) = ToDbl(pData(CONST_CNT_GT_2)) + lngSum(CONST_CNT_GT_2)
      lngSum(CONST_CNT_DEPREC_ACCR) = ToDbl(pData(CONST_CNT_DEPREC_ACCR)) + lngSum(CONST_CNT_DEPREC_ACCR)
      lngSum(CONST_CNT_ASSET_NET_VALUE) = ToDbl(pData(CONST_CNT_ASSET_NET_VALUE)) + lngSum(CONST_CNT_ASSET_NET_VALUE)
      
      For j = CONST_CNT_HAS - 1 To CONST_CNT_ASSET_NET_VALUE  ' sum total
         lngTotalSum(j) = lngTotalSum(j) + ToDbl(pData(j))
      Next j
      If pData(CONST_RECORD_TYPE) <> "1" Then
         pData(CONST_EQ_TYPE_CODE) = ""
         For j = CONST_CNT_HAS To CONST_CNT_ASSET_NET_VALUE
            pData(j) = MyFormat_number(lngSum(j))
         Next j
         ReDim lngSum(CONST_SER_COL_COUNT - 1) As Double
      End If
      
      mTotalCntHas = mTotalCntHas + CDbl(pTmpCntHas)
      mTotalDeprecAccr = mTotalDeprecAccr + CDbl(pTmpDeprecAccr)
      mTotalAssetNetValue = mTotalAssetNetValue + CDbl(pTmpAssetNetValue)
       
      mCArray.Add pData
      
      pTmpCntHas = ""
      pTmpDeprecAccr = ""
      pTmpAssetNetValue = ""

   Next i
   ReDim pData(CONST_SER_COL_COUNT - 1) As String
   pData(CONST_EQ_FRAME_GRP_NAME) = "รวมทั้งสิ้น"
   pData(CONST_RECORD_TYPE) = "3"
   For j = CONST_CNT_HAS - 1 To CONST_CNT_ASSET_NET_VALUE
      pData(j) = MyFormat_number(lngTotalSum(j))
   Next j
      mCArray.Add pData


   mCGridEX.Rebind
   txtTotal.Text = Format_Number(mTotalCntHas, 0)
   txtDeprecAccr.Text = Format_Number(mTotalDeprecAccr, 2)
   txtAssetNetValue.Text = Format_Number(mTotalAssetNetValue, 2)
   
    LoadData = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Dim mRowCurrent As Long
   
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         Call FillData
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyFormat_number(sData As Double) As String
On Error GoTo ErrHandle
      
   MyFormat_number = Format_Number(sData)
   MyFormat_number = Replace(MyFormat_number, ".00", "")
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyFormat_number")
   Err.Raise gErrhandler.LastErrNo, "MyFormat_number", gErrhandler.LastErrMsg
End Function

Private Function FillData() As Boolean
On Error GoTo ErrHandle

   Dim pEqTypeCode As String
   Dim pRentGroupCode As String

   FillData = False

'   pEqTypeCode = mCArray(grdData.row, CONST_EQ_TYPE_CODE)
'   pRentGroupCode = mCArray(grdData.row, CONST_RENT_GROUP_CODE)
'   txtEqTypeAndRentGroupCode.Text = pEqTypeCode & "-" & pRentGroupCode
'   txtRentGroupName.Text = mCArray(grdData.row, CONST_RENT_GROUP_NAME)


   FillData = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function
