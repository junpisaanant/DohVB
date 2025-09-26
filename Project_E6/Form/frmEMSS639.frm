VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS639 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาศูนย์เครื่องจักรกล"
   ClientHeight    =   6195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9330
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6195
   ScaleWidth      =   9330
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8010
      TabIndex        =   6
      Top             =   5760
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   5760
      Width           =   1230
   End
   Begin VB.Frame fService_option 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1335
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   9225
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7725
         TabIndex        =   3
         Top             =   915
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7725
         TabIndex        =   2
         Top             =   555
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   1695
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
         Left            =   1695
         TabIndex        =   0
         Top             =   570
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblCond 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลที่สามารถดำเนินการจัดซื้อแทนได้"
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
         Left            =   1695
         TabIndex        =   10
         Top             =   210
         Width           =   6210
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   9
         Top             =   930
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   60
         TabIndex        =   8
         Top             =   570
         Width           =   1545
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4350
      Left            =   0
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1365
      Width           =   9210
      _ExtentX        =   16245
      _ExtentY        =   7673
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
      FormatStyle(1)  =   "frmEMSS639.frx":0000
      FormatStyle(2)  =   "frmEMSS639.frx":00E0
      FormatStyle(3)  =   "frmEMSS639.frx":023C
      FormatStyle(4)  =   "frmEMSS639.frx":02EC
      FormatStyle(5)  =   "frmEMSS639.frx":03A0
      FormatStyle(6)  =   "frmEMSS639.frx":0478
      FormatStyle(7)  =   "frmEMSS639.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS639.frx":0550
   End
End
Attribute VB_Name = "frmEMSS639"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS639"
Private Const SCREEN_ID = "EMSS639"
Private Const TITLE_NAME = "ค้นหาข้อมูลศูนย์เครื่องจักรกลที่สามารถดำเนินการจัดซื้อแทนได้"

Private Const CONST_COL_COUNT = 7

Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_ORG_CENTER = 3
Private Const CONST_ORG_TASK = 4
Private Const CONST_ORG_LEVEL = 5
Private Const CONST_STATUS = 6


Private mORG_ID As Long
Private mORG_CODE As String
Private mORG_SUBCODE As String
Private mORG_NAME As String
Private mORG_CENTER As String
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
Dim pMsgDetail As String

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property
Public Property Let gService_Type(pData As String)
   mServiceType = pData
End Property
'Public Property Let gAmphur_Level(pData As String)
'   mAmphurLevel = pData
'End Property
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


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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
         grdData.row = 1
      Else
         If Trim$(mskOrgCode.Text) <> "___-__" Then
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

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
    
'   mServiceType = gUser.Org_Level
'   If mServiceType = gOrgIntType.External Then              'E
'    Label3.Caption = ORG_SEARCH_EX                          '"ภายนอกกรมทางหลวง"
'   ElseIf mServiceType = gOrgLevel.Department Then          'D
'    Label3.Caption = ORG_SEARCH_IN_ALL                      '"ภายในกรมทางหลวงทั้งหมด"
'   ElseIf mServiceType = gOrgLevel.Region Then              'R
'    Label3.Caption = ORG_SEARCH_IN_REGION                   '"สำนักและศูนย์เครื่องจักรกลในสังกัด"
'   ElseIf mServiceType = gOrgLevel.Province Then            'P
'    Label3.Caption = ORG_SEARCH_IN_PROVINCE                 '"แขวงและศูนย์เครื่องจักรกลในสังกัด"
'   End If
   'lblCond.Caption = "ศูนย์เครื่องจักรกลในสายบังคับบัญชา"
   
   cmdChoose.enabled = False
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
   mskOrgCode.Text = "___-__"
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
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงศูนย์เครื่องจักรกล", 0, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignCenter)
   m_TotalWidth = 8

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   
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
Dim sName As String
Dim sHaveLike As String
Dim Rowcount As Long
Dim pData() As String
Dim i As Long
   MySearchClick = False
'      sOrg = Replace(MskEd.Text, "-", "")
'      sOrg_code = Mid(Replace(sOrg, "_", ""), 1, 3)
'      sOrg_subcode = Mid(sOrg, 4, 2)
'      If Len(sOrg_code) = 3 And Trim$(sOrg_subcode) = "__" Then
'         MskEd.Text = sOrg_code & "-00"
'      End If
   
   'sCode = Trim$(mskOrgCode)
   sName = Trim$(txtOrgName.Text)
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not sCode = "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sCode) Then GoTo BEFORE_EXIT
   End If
   If Not sName = "" Then
      Call ReplaceStarWithPercent(sName, sHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", sName) Then GoTo BEFORE_EXIT
   Else
      sHaveLike = "N"
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME_LIKE", sHaveLike) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "U") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.ORG_LEVEL) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_LstOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      gDetail = gSASc.GetLastError
'      Call MsgBox(GetMsg(Load_Data_Fail), vbExclamation)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   Select Case val(sData)
   
      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Invalid_Data), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_DUPLICATE_DATA ' 1003
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Duplicate_Data), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_DATA_NOT_FOUND ' 1004
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(No_Data_Found), vbExclamation)
         If ((mskOrgCode.Text <> "___-__") And (txtOrgName.Text = "")) Then
            mskOrgCode.SetFocus
            Call SetHighLightMaskEdBox(mskOrgCode)
         ElseIf ((mskOrgCode.Text <> "___-__") And (txtOrgName.Text <> "")) Then
            Call ClearField
            mskOrgCode.SetFocus
            Call SetHighLightMaskEdBox(mskOrgCode)
         End If
         GoTo BEFORE_EXIT
      Case RET_INVALID_PRECONDITION ' 1005
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
         
      Case RET_INVALID_DATABASE ' 1006
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(edit_Data_Fail), vbExclamation)
         GoTo BEFORE_EXIT
      Case RET_OVER_MAX_LIMIT_ROW ' 1007
   End Select
   mCArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String
'   If Not mLock.LockUI Then
'      Exit Function
'   End If

'   For i = 0 To Rowcount - 1
'
'      pData(CONST_ORG_ID) = SASDGetValue_Array(gSASc, rcode, "ORG_ID", i)
'   Next i
   For i = 0 To Rowcount - 1
      pData(CONST_ORG_ID) = gSASc.SASDGetValue(rcode, "ORG_ID" & "[" & i & "]")
      pData(CONST_ORG_CODE) = gSASc.SASDGetValue(rcode, "ORG_CODE" & "[" & i & "]") & "-" & gSASc.SASDGetValue(rcode, "ORG_SUBCODE" & "[" & i & "]")
      pData(CONST_ORG_NAME) = gSASc.SASDGetValue(rcode, "ORG_NAME" & "[" & i & "]")

      If (gSASc.SASDGetValue(rcode, "ORG_CENTER" & "[" & i & "]") = "Y") Then
         pData(CONST_ORG_CENTER) = "ส่วนกลาง"
      ElseIf (gSASc.SASDGetValue(rcode, "ORG_CENTER" & "[" & i & "]") = "N") Then
         pData(CONST_ORG_CENTER) = "ภูมิภาค"
      End If
      'pData(CONST_ORG_CENTER) = gSASc.SASDGetValue(rcode, "ORG_CENTER" & "[" & i & "]")


      If (gSASc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "C") Then
         pData(CONST_ORG_TASK) = "งานก่อสร้าง"
      ElseIf (gSASc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "M") Then
         pData(CONST_ORG_TASK) = "งานบำรุง"
      ElseIf (gSASc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]") = "S") Then
         pData(CONST_ORG_TASK) = "สนับสนุน"
      End If
      'pData(CONST_ORG_TASK) = gSASc.SASDGetValue(rcode, "ORG_TASK" & "[" & i & "]")


      If (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "D") Then
         pData(CONST_ORG_LEVEL) = "กรม"
      ElseIf ((gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "1") Or (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "R")) Then
         pData(CONST_ORG_LEVEL) = "สำนัก / ศูนย์ / กอง"
      ElseIf ((gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "2") Or (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "P")) Then
         pData(CONST_ORG_LEVEL) = "แขวง / โครงการ / ส่วน"
      ElseIf ((gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "3") Or (gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]") = "A")) Then
         pData(CONST_ORG_LEVEL) = "หมวด"
      End If
      'pData(CONST_ORG_LEVEL) = gSASc.SASDGetValue(rcode, "ORG_LEVEL" & "[" & i & "]")


      If (gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]") = "Y") Then
         pData(CONST_STATUS) = "ใช้งาน"
      ElseIf (gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]") = "N") Then
         pData(CONST_STATUS) = "ยกเลิก"
      End If
      'pData(CONST_STATUS) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
      mCArray.Add pData
   Next i
   mCGridEx.Rebind
   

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
   If mCArray.ItemCount > 0 Then
      Call MyChooseClick
      Me.Hide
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
   
   mORG_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_ID)
   
   strCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_CODE)
   i = InStr(strCode, "-")
   sCode = Left$(strCode, i - 1)
   sSubCode = Mid$(strCode, i + 1)
   'mORG_CODE = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_CODE)
   'mORG_SUBCODE = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_SUBCODE)
   mORG_CODE = sCode
   mORG_SUBCODE = sSubCode
   mORG_NAME = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_NAME)
   mORG_CENTER = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_CENTER)
   mORG_TASK = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_TASK)
   mORG_LEVEL = mCArray.data(grdData.RowIndex(grdData.row), CONST_ORG_LEVEL)
   mSTATUS = mCArray.data(grdData.RowIndex(grdData.row), CONST_STATUS)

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

   'sCode = ""
   'sSubCode = ""
   
   '###-##
   i = InStr(strTEMP, "-")
   strCode = Left$(strTEMP, i - 1)
   strSubCode = Mid$(strTEMP, i + 1)
   
 
   If Not IsNumeric(strCode) Then
      Call MsgBox("กรุณากรอกรหัสศูนย์เครื่องจักรกล 3 หลักให้ครบ", vbExclamation)
      strCode = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(strSubCode) Then
      If strSubCode <> "__" Then
         Call MsgBox("กรุณากรอกรหัสศูนย์เครื่องจักรกลให้ครบ", vbExclamation)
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

