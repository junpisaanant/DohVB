VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS725 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6630
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9330
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   9330
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fService_option 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1335
      Left            =   60
      TabIndex        =   7
      Top             =   45
      Width           =   9225
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7725
         TabIndex        =   2
         Top             =   555
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7725
         TabIndex        =   3
         Top             =   915
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   1380
         TabIndex        =   1
         Top             =   930
         Width           =   5550
         _ExtentX        =   9790
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   570
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Labelcondition 
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "เครื่องจักรงานเงินทุน ฯ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1395
         TabIndex        =   10
         Top             =   180
         Width           =   4500
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   9
         Top             =   570
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   8
         Top             =   930
         Width           =   1185
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   6210
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8055
      TabIndex        =   6
      Top             =   6210
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4755
      Left            =   60
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1410
      Width           =   9210
      _ExtentX        =   16245
      _ExtentY        =   8387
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS725.frx":0000
      FormatStyle(2)  =   "frmEMSS725.frx":015C
      FormatStyle(3)  =   "frmEMSS725.frx":020C
      FormatStyle(4)  =   "frmEMSS725.frx":02C0
      FormatStyle(5)  =   "frmEMSS725.frx":0398
      FormatStyle(6)  =   "frmEMSS725.frx":0450
      FormatStyle(7)  =   "frmEMSS725.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS725.frx":0550
   End
End
Attribute VB_Name = "frmEMSS725"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS725"
Private Const SCREEN_ID = "EMSS725"
Private Const TITLE_NAME = "ค้นหาข้อมูลหน่วยงานปัจจุบัน"

'Private Const CONST_COL_COUNT = 8
Private Const CONST_COL_COUNT = 7

Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
'Private Const CONST_ORG_SUBCODE = 2
'Private Const CONST_ORG_NAME = 3
'Private Const CONST_ORG_CENTER = 4
'Private Const CONST_ORG_TASK = 5
'Private Const CONST_ORG_LEVEL = 6
'Private Const CONST_STATUS = 7
Private Const CONST_ORG_NAME = 2
Private Const CONST_ORG_CENTER = 3
Private Const CONST_ORG_TASK = 4
Private Const CONST_ORG_LEVEL = 5
Private Const CONST_STATUS = 6


Private mOrg_ID As Long
Private mOrg_Code As String
Private mORG_SUBCODE As String
Private mOrg_Name As String
Private mOrg_Center As String
Private mORG_TASK As String
Private mORG_LEVEL As String
Private mSTATUS As String

Private m_Cancel As Boolean
Dim mavarData() As Variant
Dim mRowCount As Long

Private mServiceType As String
Private Const mAmphurLevel = "N"

Private sCode As String
Private sSubCode As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property
Public Property Let gService_Type(pData As String)
   mServiceType = pData
End Property
'Public Property Let gAmphur_Level(pData As String)
'   mAmphurLevel = pData
'End Property
Public Property Get gOrg_ID() As Long
   gOrg_ID = mOrg_ID
End Property

Public Property Get gOrg_Code() As String
   gOrg_Code = mOrg_Code
End Property

Public Property Get gORG_SUBCODE() As String
   gORG_SUBCODE = mORG_SUBCODE
End Property
Public Property Get gOrg_Name() As String
   gOrg_Name = mOrg_Name
End Property

Public Property Get gOrg_Center() As String
   gOrg_Center = mOrg_Center
End Property

Public Property Get gORG_TASK() As String
   gORG_TASK = mORG_TASK
End Property
Public Property Get gORG_LEVEL() As Long
   gORG_LEVEL = mORG_LEVEL
End Property

Public Property Get gSTATUS() As String
   gSTATUS = mSTATUS
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call InitGrid
   cmdChoose.enabled = False
   sCode = ""
   sSubCode = ""

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   If MyChooseClick Then
      Me.Hide
   End If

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


Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = Nothing
   Set mCArray = Nothing

   Unload Me
   m_Cancel = True


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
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


   mLock.UnlockUI
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not MySearchClick Then cmdChoose.enabled = False: GoTo BEFORE_EXIT
   
   cmdChoose.enabled = True

   If grdData.enabled Then
      If grdData.ItemCount > 0 Then
         grdData.SetFocus
         grdData.Row = 1
      Else
         If Trim$(mskOrgCode.Text) <> gConstOrgAddressFormat Then
            mskOrgCode.SetFocus
            Call SetHighLightMaskEdBox(mskOrgCode)
         ElseIf Trim$(txtOrgName.Text) <> "" Then
            txtOrgName.SetFocus
         End If
      End If
   End If
   
   Screen.MousePointer = vbDefault
      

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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mskOrgCode.Mask = gConstOrg
   If mServiceType = "E" Then
      Labelcondition.Caption = "ภายนอกกรมทางหลวง"
   ElseIf mServiceType = "D" Then
      Labelcondition.Caption = "ภายในกรมทางหลวงทั้งหมด"
   ElseIf mServiceType = "R" Then
      Labelcondition.Caption = "สำนักและหน่วยงานในสังกัด"
   ElseIf mServiceType = "P" Then
      Labelcondition.Caption = "แขวงและหน่วยงานในสังกัด"
   Else
      Labelcondition.Caption = "หน่วยงานทั้งหมด"
   End If
     
   cmdChoose.enabled = False
   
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


Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mLock.UnlockUI
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   If Not mskOrgCode.enabled Then
      mskOrgCode.enabled = True
   End If
   mskOrgCode.Text = gConstOrgFormat
   mskOrgCode.SetFocus
   'Call SetHighLightMaskEdBox(mskOrgCode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim colNew As JSColumn

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหน่วยงาน", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 2, jgexAlignCenter)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงานย่อย", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนกลาง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระดับหน่วยงาน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   m_TotalWidth = 14

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   mCArray.Clear
   mCGridEx.DataClear
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String

Dim sService_option As String
Dim sAmphur_level As String
Dim sOrg_code As String
Dim sOrg_subcode As String
Dim sOrg_name As String
Dim sOrg_name_like As String
Dim sStatus As String
Dim sOrder_by As String
Dim sHaveLike As String

Dim Rowcount As Long
Dim pData() As String
Dim i As Long
Dim blnFlagOverLimitRows As Boolean
   
   mLock.UnlockUI
   MySearchClick = False
   
   sOrg_code = sCode           'Get From Validate
   sOrg_subcode = sSubCode     'Get From Validate
   sOrg_name = Trim$(txtOrgName.Text)
   
   sService_option = mServiceType
   sAmphur_level = mAmphurLevel
   sOrg_name_like = "N"
     
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
     
   If sOrg_code <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
   End If
   
   If sOrg_subcode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrg_subcode) Then GoTo BEFORE_EXIT
   End If
   
   If sOrg_name <> "" Then
      Call ReplaceStarWithPercent(sOrg_name, sOrg_name_like)
      If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", sOrg_name) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME_LIKE", sOrg_name_like) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMPHUR_LEVEL", sAmphur_level) Then GoTo BEFORE_EXIT
        
'   rcode = gSASc.CallService("E1_SrhOrg", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      gDetail = gSASc.GetLastError
'      Call MsgBox(GetMsg(Load_Data_Fail), vbExclamation)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_SrhOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   
   Select Case val(sData)
   Case RET_OVER_MAX_LIMIT_ROW

      blnFlagOverLimitRows = True
   
   Case RET_DATA_NOT_FOUND
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
         If ((mskOrgCode.Text <> gConstOrgFormat) And (txtOrgName.Text = "")) Then
            mskOrgCode.SetFocus
            Call SetHighLightMaskEdBox(mskOrgCode)
         ElseIf ((mskOrgCode.Text <> gConstOrgFormat) And (txtOrgName.Text <> "")) Then
            Call ClearField
            mskOrgCode.SetFocus
            Call SetHighLightMaskEdBox(mskOrgCode)
         End If
         GoTo BEFORE_EXIT
   Case Else
      If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   End Select
   
   mCArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String
   If Not mLock.LockUI Then
      Exit Function
   End If

   For i = 0 To Rowcount - 1
      pData(CONST_ORG_ID) = SASDGetValue_Array(gSASc, rcode, "ORG_ID", i)
      pData(CONST_ORG_CODE) = SASDGetValue_Array(gSASc, rcode, "ORG_CODE", i) & "-" & SASDGetValue_Array(gSASc, rcode, "ORG_SUBCODE", i)
      '''pData(CONST_ORG_SUBCODE) = gSASc.SASDGetValue(rcode, "ORG_SUBCODE" & "[" & i & "]")
      pData(CONST_ORG_NAME) = SASDGetValue_Array(gSASc, rcode, "ORG_NAME", i)
      
      pData(CONST_ORG_CENTER) = Get_Mod_Name("ORG_CENTER", SASDGetValue_Array(gSASc, rcode, "ORG_CENTER", i))
      pData(CONST_ORG_TASK) = Get_Mod_Name("ORG_TASK", SASDGetValue_Array(gSASc, rcode, "ORG_TASK", i))
      pData(CONST_ORG_LEVEL) = Get_Mod_Name("ORG_LEVEL", SASDGetValue_Array(gSASc, rcode, "ORG_LEVEL", i))
      pData(CONST_STATUS) = Get_Mod_Name("STATUS", SASDGetValue_Array(gSASc, rcode, "STATUS", i))
      
      mCArray.Add pData
   Next i
   mCGridEx.Rebind
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & Rowcount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   MySearchClick = True

BEFORE_EXIT:
   sCode = ""
   sSubCode = ""
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   sCode = ""
   sSubCode = ""
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle


   Set mLock = Nothing
  
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
           
      Call MyChooseClick
      Me.Hide
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   If KeyCode = vbKeyReturn Then
      KeyCode = 0
      Call MyChooseClick
      Me.Hide
   End If
      

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strCode As String

   MyChooseClick = False
   
   sCode = ""
   sSubCode = ""
   
   mOrg_ID = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_ID)
   
   strCode = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_CODE)
   i = InStr(strCode, "-")
   sCode = Left$(strCode, i - 1)
   sSubCode = mID$(strCode, i + 1)
   'mORG_CODE = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_CODE)
   'mORG_SUBCODE = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_SUBCODE)
   mOrg_Code = sCode
   mORG_SUBCODE = sSubCode
   mOrg_Name = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_NAME)
   mOrg_Center = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_CENTER)
   mORG_TASK = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_TASK)
   mORG_LEVEL = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_LEVEL)
   mSTATUS = mCArray.data(grdData.RowIndex(grdData.Row), CONST_STATUS)

   MyChooseClick = True
   
   m_Cancel = False
   Call ClearField
   Call InitGrid

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sOrgID As String
   Dim sOrgName As String

   If mskOrgCode.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrgCode, , Label1.Caption) Then mLock.UnlockUI: If mskOrgCode.enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode, Label1.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCode.enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      txtOrgName.Text = sOrgName
      mOrg_ID = sOrgID
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub mskOrgCode_GotFocus()
'On Error GoTo ErrHandle
'
'
'   Call SetHighLightMaskEdBox(mskOrgCode)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtOrgName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mCArray.Clear
   mCGridEx.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtOrgName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOrgName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

Dim sFormat As String
   
   If Not mLock.LockUI Then
      Exit Function
   End If

   mLock.UnlockUI
   ValidateData = False
   
   If Trim$(mskOrgCode.Text) = "___-__" And Trim$(txtOrgName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode.Text) <> "___-__" Then
      If Not SplitOrgCode(Trim$(mskOrgCode.Text), sCode, sSubCode) Then
         'Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function SplitOrgCode(strTEMP As String, Optional ByRef strCode As String, Optional ByRef strSubCode As String) As Boolean
On Error GoTo ErrHandle

Dim i As Long

   SplitOrgCode = False

   sCode = ""
   sSubCode = ""
   
   '###-##
   i = InStr(strTEMP, "-")
   strCode = Left$(strTEMP, i - 1)
   strSubCode = mID$(strTEMP, i + 1)
   
 
   If Not IsNumeric(strCode) Then
      Call MsgBox("กรุณากรอกรหัสหน่วยงาน 3 หลักให้ครบ", vbExclamation, MSG_TITLE_EXCLAMATION)
      
      strCode = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(strSubCode) Then
      If strSubCode <> "__" Then
         Call MsgBox("กรุณากรอกรหัสหน่วยงานให้ครบ", vbExclamation, MSG_TITLE_EXCLAMATION)
         strSubCode = ""
         GoTo BEFORE_EXIT
      End If
      strSubCode = ""
   End If
  
   SplitOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrgCode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
