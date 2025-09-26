VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmLookUpOrg 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6825
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   10710
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fService_option 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1200
      Left            =   60
      TabIndex        =   7
      Top             =   0
      Width           =   10515
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   345
         Left            =   8655
         TabIndex        =   2
         Top             =   330
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   8655
         TabIndex        =   3
         Top             =   735
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   1860
         TabIndex        =   1
         Top             =   735
         Width           =   4515
         _extentx        =   7964
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxvalue        =   0
         maxlength       =   0
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmLookUpOrg.frx":0000
      End
      Begin MSMask.MaskEdBox MskOrg_Code 
         Height          =   300
         Left            =   1860
         TabIndex        =   0
         Top             =   330
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   225
         TabIndex        =   9
         Top             =   330
         Width           =   1545
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   315
         TabIndex        =   8
         Top             =   735
         Width           =   1455
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9315
      TabIndex        =   6
      Top             =   6375
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5055
      Left            =   75
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1245
      Width           =   10470
      _ExtentX        =   18468
      _ExtentY        =   8916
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
      FormatStyle(1)  =   "frmLookUpOrg.frx":002C
      FormatStyle(2)  =   "frmLookUpOrg.frx":0188
      FormatStyle(3)  =   "frmLookUpOrg.frx":0238
      FormatStyle(4)  =   "frmLookUpOrg.frx":02EC
      FormatStyle(5)  =   "frmLookUpOrg.frx":03C4
      FormatStyle(6)  =   "frmLookUpOrg.frx":047C
      ImageCount      =   0
      PrinterProperties=   "frmLookUpOrg.frx":055C
   End
End
Attribute VB_Name = "frmLookUpOrg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmLookUpOrg"
Private Const SCREEN_ID = "frmLookUpOrg"
Private Const TITLE_NAME = "ค้นหาข้อมูลหน่วยงาน"

Private Enum COL
   ORG_FULLCODE
   ORG_NAME
   ORG_TASK_NAME
   ''''''
   ORG_ID
   ORG_CENTER
   ORG_TASK
   ORG_LEVEL
   ADDR_NO
   ADDR_MOO
   ADDR_BUILDING
   ADDR_ROAD
   ADDR_TUMBON
   ADDR_AMPHUR
   PRV_NAME
   PRV_CODE
   ADDR_POSTCODE
   TEL
   FAX
   FINANCE_PLACE
   AREA_CODE
   FUND_CODE
   FUND_ORG_CODE
   FUND_ACC_CODE
   count
End Enum
Private mClsOrg As clsOrg
Private mORG_ID As Long
Private mORG_CODE As String
Private mORG_SUBCODE As String
Private mORG_NAME As String
Private mORG_CENTER As String
Private mORG_TASK As String
Private mORG_LEVEL As String
Private mStatus As String
Private mLet_Status As String
Private m_Cancel As Boolean
Dim mavarData() As Variant
Dim mRowCount As Long

Private mSrhOptions As String

Private mLet_ServiceType As String
Private mLet_AmphurLevel As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private sCode As String
Private sSubCode As String

Private m_OPTION_STATUS As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property
Public Property Get Cancel() As Boolean
      Cancel = m_Cancel
End Property
Public Property Get CLS_ORG() As clsOrg
      Set CLS_ORG = mClsOrg
End Property

Public Property Let gService_Type(pData As String)
   mLet_ServiceType = pData
End Property
Public Property Let gStatus(pData As String)
   mLet_Status = pData
End Property
Public Property Let gAmphur_Level(pData As String)
   mLet_AmphurLevel = pData
End Property
Public Property Get gORG_ID() As Long
   gORG_ID = mORG_ID
End Property

Public Property Get gORG_CODE() As String
   gORG_CODE = mORG_CODE
End Property

Public Property Get gORG_SUBCODE() As String
   gORG_SUBCODE = mORG_SUBCODE
End Property
Public Property Get gORG_NAME() As String
   gORG_NAME = mORG_NAME
End Property

Public Property Get gORG_CENTER() As String
   gORG_CENTER = mORG_CENTER
End Property

Public Property Get gORG_TASK() As String
   gORG_TASK = mORG_TASK
End Property
Public Property Get gORG_LEVEL() As Long
   gORG_LEVEL = mORG_LEVEL
End Property

Public Property Get gStatus() As String
   gStatus = mStatus
End Property

Public Property Let SearchOptions(sOptions As String)
   mSrhOptions = sOptions
End Property


Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
'   Call InitGrid
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call MyChooseClick
      'Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   
   m_Cancel = True
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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
      
   Screen.MousePointer = vbHourglass
   
   If Not validateData Then
      'Call ClearField
      mCArray.Clear
      mCGridEX.Rebind
      If MskOrg_Code.Enabled Then
         mLock.UnlockUI
         MskOrg_Code.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
     ' Call ClearField
      cmdChoose.Enabled = False
      mCArray.Clear
      mCGridEX.Rebind
      MskOrg_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True
   mLock.UnlockUI
   grdData.SetFocus

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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
Dim strSrhOption As String

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mClsOrg = New clsOrg
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   If mSrhOptions = WHERE_ONLY_CENTER_ORG Then
      strSrhOption = "ค้นหาเฉพาะหน่วยงานส่วนกลาง"
   ElseIf mSrhOptions = WHERE_ONLY_NOT_CENTER_ORG Then
      strSrhOption = "ค้นหาเฉพาะหน่วยงานส่วนภูมิภาค"
   ElseIf mSrhOptions = WHERE_ALL_ORG Then
      strSrhOption = ""
   End If
   
   Me.caption = TITLE_NAME & Space(1) & IIf(strSrhOption <> "", " [ เงือนไข : " & strSrhOption & Space(1) & " ] ", "") & "[" & SCREEN_ID & "]"
   MskOrg_Code.Mask = gConstOrg
   
   m_Cancel = True
   cmdChoose.Enabled = False
   Screen.MousePointer = vbDefault
   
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
  Unload Me
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstOrgFormat
      End If
   Next
   sCode = ""
   sSubCode = ""
   mLock.UnlockUI
   MskOrg_Code.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim colNew As JSColumn

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 5, jgexAlignLeft)
   m_TotalWidth = 18

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 460)

   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   mCArray.Clear
   mCGridEX.DataClear
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sOrg_Code As String
Dim sORG_NAME As String
Dim Rowcount As Long
Dim cls As clsPipeData
Dim pData() As String
Dim i As Long

   LoadData = False
   sOrg_Code = Unformat_Org(MskOrg_Code.Text)
   sORG_NAME = Trim$(txtOrgName.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_NAME", sORG_NAME) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", IIf(mSrhOptions = WHERE_ALL_ORG, "", mSrhOptions)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A1_LstOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   mCArray.Clear
   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.ORG_CENTER, "ORG_CENTER")
   Call cls.SetValue(COL.ORG_TASK, "ORG_TASK")
   Call cls.SetValue(COL.ORG_LEVEL, "ORG_LEVEL")
   Call cls.SetValue(COL.ADDR_NO, "ADDR_NO")
   Call cls.SetValue(COL.ADDR_MOO, "ADDR_MOO")
   Call cls.SetValue(COL.ADDR_BUILDING, "ADDR_BUILDING")
   Call cls.SetValue(COL.ADDR_ROAD, "ADDR_ROAD")
   Call cls.SetValue(COL.ADDR_TUMBON, "ADDR_TUMBON")
   Call cls.SetValue(COL.ADDR_AMPHUR, "ADDR_AMPHUR")
   Call cls.SetValue(COL.PRV_NAME, "PRV_NAME")
   Call cls.SetValue(COL.PRV_CODE, "PRV_CODE")
   Call cls.SetValue(COL.ADDR_POSTCODE, "ADDR_POSTCODE")
   Call cls.SetValue(COL.TEL, "TEL")
   Call cls.SetValue(COL.FAX, "FAX")
   Call cls.SetValue(COL.FINANCE_PLACE, "FINANCE_PLACE")
   Call cls.SetValue(COL.AREA_CODE, "AREA_CODE")
   Call cls.SetValue(COL.FUND_CODE, "FUND_CODE")
   Call cls.SetValue(COL.FUND_ORG_CODE, "FUND_ORG_CODE")
   Call cls.SetValue(COL.FUND_ACC_CODE, "FUND_ACC_CODE")
   

   
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count - 1) As String
      
      pData(COL.ORG_FULLCODE) = Format_Org(cls.GetValue(COL.ORG_FULLCODE))
      pData(COL.ORG_NAME) = cls.GetValue(COL.ORG_NAME)
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_TASK) = cls.GetValue(COL.ORG_TASK)
      pData(COL.ORG_CENTER) = cls.GetValue(COL.ORG_CENTER)
      pData(COL.ORG_LEVEL) = cls.GetValue(COL.ORG_LEVEL)
      pData(COL.ADDR_NO) = cls.GetValue(COL.ADDR_NO)
      pData(COL.ADDR_MOO) = cls.GetValue(COL.ADDR_MOO)
      pData(COL.ADDR_BUILDING) = cls.GetValue(COL.ADDR_BUILDING)
      pData(COL.ADDR_ROAD) = cls.GetValue(COL.ADDR_ROAD)
      pData(COL.ADDR_TUMBON) = cls.GetValue(COL.ADDR_TUMBON)
      pData(COL.ADDR_AMPHUR) = cls.GetValue(COL.ADDR_AMPHUR)
      pData(COL.PRV_NAME) = cls.GetValue(COL.PRV_NAME)
      pData(COL.ADDR_POSTCODE) = cls.GetValue(COL.ADDR_POSTCODE)
      pData(COL.TEL) = cls.GetValue(COL.TEL)
      pData(COL.FAX) = cls.GetValue(COL.FAX)
      pData(COL.FINANCE_PLACE) = cls.GetValue(COL.FINANCE_PLACE)
      pData(COL.AREA_CODE) = cls.GetValue(COL.AREA_CODE)
      pData(COL.FUND_CODE) = cls.GetValue(COL.FUND_CODE)
      pData(COL.FUND_ORG_CODE) = cls.GetValue(COL.FUND_ORG_CODE)
      pData(COL.FUND_ACC_CODE) = cls.GetValue(COL.FUND_ACC_CODE)
      pData(COL.PRV_CODE) = cls.GetValue(COL.PRV_CODE)
      
      Select Case pData(ORG_TASK)
         Case "C": pData(ORG_TASK_NAME) = "งานก่อสร้าง"
         Case "M": pData(ORG_TASK_NAME) = "งานบำรุง"
         Case "S": pData(ORG_TASK_NAME) = "งานสนับสนุน"
         Case Else: pData(ORG_TASK_NAME) = ""
      End Select
      
      mCArray.Add pData
   Next i
   mCGridEX.Rebind
   
   If Not SASDFree(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set mLock = Nothing
   Set frmLookUpOrg = Nothing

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
      'Me.Hide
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


   MyChooseClick = False
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mORG_CODE = mCArray(grdData.row, COL.ORG_FULLCODE)
   mORG_NAME = mCArray(grdData.row, COL.ORG_NAME)
   mORG_ID = mCArray(grdData.row, COL.ORG_ID)
   
   mClsOrg.ADDR_AMPHUR = mCArray(grdData.row, COL.ADDR_AMPHUR)
   mClsOrg.ADDR_BUILDING = mCArray(grdData.row, COL.ADDR_BUILDING)
   mClsOrg.ADDR_MOO = mCArray(grdData.row, COL.ADDR_MOO)
   mClsOrg.ADDR_NO = mCArray(grdData.row, COL.ADDR_NO)
   mClsOrg.ADDR_POSTCODE = mCArray(grdData.row, COL.ADDR_POSTCODE)
   mClsOrg.ADDR_ROAD = mCArray(grdData.row, COL.ADDR_ROAD)
   mClsOrg.ADDR_TUMBON = mCArray(grdData.row, COL.ADDR_TUMBON)
   mClsOrg.AREA_CODE = mCArray(grdData.row, COL.AREA_CODE)
   mClsOrg.FAX = mCArray(grdData.row, COL.FAX)
   mClsOrg.FINANCE_PLACE = mCArray(grdData.row, COL.FINANCE_PLACE)
   mClsOrg.FUND_ACC_CODE = mCArray(grdData.row, COL.FUND_ACC_CODE)
   mClsOrg.FUND_CODE = mCArray(grdData.row, COL.FUND_CODE)
   mClsOrg.FUND_ORG_CODE = mCArray(grdData.row, COL.FUND_ORG_CODE)
   mClsOrg.ORG_CENTER = mCArray(grdData.row, COL.ORG_CENTER)
   mClsOrg.ORG_FULLCODE = mCArray(grdData.row, COL.ORG_FULLCODE)
   mClsOrg.ORG_ID = mCArray(grdData.row, COL.ORG_ID)
   mClsOrg.ORG_LEVEL = mCArray(grdData.row, COL.ORG_LEVEL)
   mClsOrg.ORG_NAME = mCArray(grdData.row, COL.ORG_NAME)
   mClsOrg.ORG_TASK = mCArray(grdData.row, COL.ORG_TASK)
   mClsOrg.ORG_TASK_NAME = mCArray(grdData.row, COL.ORG_TASK_NAME)
   mClsOrg.PRV_NAME = mCArray(grdData.row, COL.PRV_NAME)
   mClsOrg.PRV_CODE = mCArray(grdData.row, COL.PRV_CODE)
   mClsOrg.TEL = mCArray(grdData.row, COL.TEL)
   
   
   MyChooseClick = True
   m_Cancel = False
   Me.Hide

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function validateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   validateData = False
   
   If MskOrg_Code.Text = gConstOrgFormat And Trim$(txtOrgName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      MskOrg_Code.SetFocus
      GoTo BEFORE_EXIT
   End If

   sCode = ""
   sSubCode = ""
   
   If Trim$(MskOrg_Code.Text) <> gConstOrgFormat Then
      If Not Validate_Org(MskOrg_Code, , Label1.caption) Then
         Call SetHighLightMaskEdBox(MskOrg_Code)
         mLock.UnlockUI
         MskOrg_Code.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not SplitOrgCode(Trim$(MskOrg_Code.Text), sCode, sSubCode) Then
         Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         MskOrg_Code.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   validateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub MskOrg_Code_Change()
On Error GoTo ErrHandle
      
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      cmdChoose.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_Code_Change")
   err.Raise gErrhandler.LastErrNo, "MskOrg_Code_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskOrg_Code_GotFocus()
On Error GoTo ErrHandle
   'Call SetHighLightMaskEdBox(MskOrg_Code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_Code_GotFocus")
   err.Raise gErrhandler.LastErrNo, "MskOrg_Code_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtOrgName_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEX.Rebind
   cmdChoose.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_Change")
   err.Raise gErrhandler.LastErrNo, "txtOrgName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtOrgName_GotFocus()
On Error GoTo ErrHandle
      Call SetHighLightTextBox(txtOrgName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtOrgName_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Function SplitOrgCode(strTemp As String, Optional ByRef strCode As String, Optional ByRef strSubCode As String) As Boolean
On Error GoTo ErrHandle

Dim i As Long

   SplitOrgCode = False

   sCode = ""
   sSubCode = ""
   
   '###-##
   i = InStr(strTemp, "-")
   strCode = Left$(strTemp, i - 1)
   strSubCode = Mid$(strTemp, i + 1)
   
   If Not IsNumeric(strCode) Then
      strCode = ""
   End If
  
   If Not IsNumeric(strSubCode) Then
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
Private Function Validate_Org(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo ErrHandle
 Dim sFormat As String
 Dim sData As String
 Dim intLenght As Integer
 Dim ASplit() As String
 Dim i As Long
   Validate_Org = False
   
   sFormat = gConstOrgFormat
   intLenght = 5
   
   If Not isRequire Then
      If MskEd.Text = sFormat Then Validate_Org = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = sFormat Then
        Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
      End If
      
      sData = ""
      sData = Replace(MskEd.Text, "_", "")
      ASplit = Split(sData, "-")
      If UBound(ASplit) > -1 Then
         If Len(ASplit(0)) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, pCaption1 & " 3 หลักแรก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         If Len(ASplit(0)) <> 3 Then
            Call GetResMsg(0, GetMsg(Missing_Data, pCaption1 & "3 หลักแรก ให้ครบ 3 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         If Len(ASplit(0)) = 3 And Len(ASplit(1)) = 1 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
         If Right$(MskEd.Text, 2) = "__" Then MskEd.Text = Mid$(MskEd.Text, 1, 3) & "-00"
      End If
   End If

   Validate_Org = True

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org")
   err.Raise gErrhandler.LastErrNo, "Validate_Org", gErrhandler.LastErrMsg
End Function
