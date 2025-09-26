VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS247 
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
   Begin GridEX20.GridEX grdData 
      Height          =   4890
      Left            =   60
      TabIndex        =   10
      Top             =   1440
      Width           =   10500
      _ExtentX        =   18521
      _ExtentY        =   8625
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
      FormatStyle(1)  =   "frmEMSS247.frx":0000
      FormatStyle(2)  =   "frmEMSS247.frx":00E0
      FormatStyle(3)  =   "frmEMSS247.frx":023C
      FormatStyle(4)  =   "frmEMSS247.frx":02EC
      FormatStyle(5)  =   "frmEMSS247.frx":03A0
      FormatStyle(6)  =   "frmEMSS247.frx":0478
      FormatStyle(7)  =   "frmEMSS247.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS247.frx":0550
   End
   Begin VB.Frame fService_option 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1335
      Left            =   60
      TabIndex        =   6
      Top             =   45
      Width           =   10515
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8805
         TabIndex        =   2
         Top             =   555
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8805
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
      Begin MSMask.MaskEdBox MskOrg_id 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   570
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "AAA-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Labelcondition 
         BackColor       =   &H00FFFFFF&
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
         Left            =   1380
         TabIndex        =   9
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
         TabIndex        =   8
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
         TabIndex        =   7
         Top             =   930
         Width           =   1185
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   4
      Top             =   6345
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9375
      TabIndex        =   5
      Top             =   6345
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS247"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS247"
Private Const SCREEN_ID = "EMSS247"
Private Const TITLE_NAME = "ค้นหาข้อมูลหน่วยงานปัจจุบัน"

Private Const CONST_COL_COUNT = 9
Private Const CONST_ORG_FULL_CODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_ORG_CENTER = 2
Private Const CONST_ORG_TASK = 3
Private Const CONST_ORG_LEVEL = 4
Private Const CONST_STATUS = 5
Private Const CONST_ORG_CODE = 6
Private Const CONST_ORG_SUBCODE = 7
Private Const CONST_ORG_ID = 8

Private mORG_ID As Long
Private mORG_CODE As String
Private mORG_SUBCODE As String
Private mORG_NAME As String
Private mORG_CENTER As String
Private mORG_TASK As String
Private mORG_LEVEL As String
Private mStatus As String
Private m_Cancel As Boolean
Dim mavarData() As Variant
Dim mRowCount As Long

Private mLet_ServiceType As String
Private mLet_AmphurLevel As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private sCode As String
Private sSubCode As String

Private mLet_INCLUDE_SUB_ORG As String
Private mLet_WITH_IN_ORG_LOGIN As String
Private mLet_STATUS As String
Private mLet_ORDER_BY As String

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property
Public Property Let gService_Type(pData As String)
   mLet_ServiceType = pData
End Property

Public Property Let gAmphur_Level(pData As String)
   mLet_AmphurLevel = pData
End Property

Public Property Let gINCLUDE_SUB_ORG(pData As String)
   mLet_INCLUDE_SUB_ORG = pData
End Property
Public Property Let gWITH_IN_ORG_LOGIN(pData As String)
   mLet_WITH_IN_ORG_LOGIN = pData
End Property
Public Property Let gORDER_BY(pData As String)
   mLet_ORDER_BY = pData
End Property


Public Property Get gORG_ID() As String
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

Public Property Get gORG_LEVEL() As String
      gORG_LEVEL = mORG_LEVEL
End Property

Public Property Let gStatus(pData As String)
      mLet_STATUS = pData
End Property

Public Property Get gORG_TASK() As String
      gORG_TASK = mORG_TASK
End Property

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
'   Call InitGrid
   cmdChoose.enabled = False
   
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
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   
   If Not ValidateData Then
      'Call ClearField
      mCArray.Clear
      mCGridEX.Rebind
      If MskOrg_id.enabled Then
         mLock.UnlockUI
         MskOrg_id.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not MySearchClick Then
     ' Call ClearField
      cmdChoose.enabled = False
      mCArray.Clear
      mCGridEX.Rebind
      MskOrg_id.SetFocus
      GoTo BEFORE_EXIT
   Else
      cmdChoose.enabled = True
      If grdData.enabled Then
         If grdData.ItemCount > 0 Then
            If grdData.enabled Then
               mLock.UnlockUI
               grdData.SetFocus
               grdData.Row = 1
            End If
         Else
            If Trim$(MskOrg_id.Text) <> "" Then
               If MskOrg_id.enabled Then
                  mLock.UnlockUI
                  MskOrg_id.SetFocus
                  Call SetHighLightMaskEdBox(MskOrg_id)
               End If
            ElseIf Trim$(txtOrgName.Text) <> "" Then
               If txtOrgName.enabled Then
                  mLock.UnlockUI
                  txtOrgName.SetFocus
               End If
            End If
         End If
      End If
   End If
   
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
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
'   Call InitForm_Style(Me, True, True, True)

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   MskOrg_id.Mask = gConstOrgAll
   If mLet_ServiceType = "E" Then
      Labelcondition.Caption = "ภายนอกกรมทางหลวง"
   ElseIf mLet_ServiceType = "D" Then
      Labelcondition.Caption = "ภายในกรมทางหลวงทั้งหมด"
   ElseIf mLet_ServiceType = "R" Then
      Labelcondition.Caption = "สำนักและหน่วยงานในสังกัด"
   ElseIf mLet_ServiceType = "P" Then
      Labelcondition.Caption = "แขวงและหน่วยงานในสังกัด"
   End If
   
   m_Cancel = True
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
   'Call SetHighLightMaskEdBox(MskOrg_id)
   MskOrg_id.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim colNew As JSColumn

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานส่วนกลาง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงาน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระดับหน่วยงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   m_TotalWidth = 27

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 460)

   Call mCArray.Init(9)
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


Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String

Dim sSERVICE_OPTION As String
Dim sAmphur_level As String
Dim sOrg_code As String
Dim sOrg_subcode As String
Dim sOrg_name As String
Dim sOrg_name_like As String
Dim sStatus As String
Dim sOrder_by As String
Dim sHaveLike As String
Dim sOrg_center As String
Dim sOrg_level As String
Dim sOrg_task As String

Dim RowCount As Long
Dim pData() As String
Dim i As Long

Dim out_ORG_ID As String
Dim out_ORG_CODE As String
Dim out_ORG_SUBCODE As String
Dim out_ORG_NAME As String
Dim out_ORG_CENTER  As String
Dim out_ORG_LEVEL As String
Dim out_Status As String
      
Dim lng_ORG_ID As Long
Dim lng_ORG_CODE As Long
Dim lng_ORG_SUBCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_ORG_CENTER As Long
Dim lng_ORG_LEVEL As Long
Dim lng_Status As Long

Dim blnFlagOverLimitRows As Boolean
Dim blnEOF As Boolean

   MySearchClick = False
'   sOrg_code = Trim$(sCode)
'   sOrg_subcode = Trim(sSubCode)
   If Trim$(MskOrg_id.Text) <> gConstOrgFormat Then
      sOrg_code = Left$(MskOrg_id.Text, 3)
      sOrg_subcode = Right$(MskOrg_id.Text, 2)
   End If
   sOrg_name = txtOrgName.Text

   sSERVICE_OPTION = mLet_ServiceType
   sAmphur_level = mLet_AmphurLevel
   sOrg_name_like = "N"
     
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID_LOGIN", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If sOrg_code <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
      If sOrg_subcode <> "" Then
         If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrg_subcode) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If sOrg_name <> "" Then
      Call ReplaceStarWithPercent(sOrg_name, sOrg_name_like)
      If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", sOrg_name) Then GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME_LIKE", sOrg_name_like) Then GoTo BEFORE_EXIT
   
   If Trim$(mLet_INCLUDE_SUB_ORG) = "" Then
      If Not SASDAddVar(gSASc, pSASD, "INCLUDE_SUB_ORG", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "INCLUDE_SUB_ORG", mLet_INCLUDE_SUB_ORG) Then GoTo BEFORE_EXIT
   End If
      
   If Trim$(mLet_WITH_IN_ORG_LOGIN) = "" Then
      If Not SASDAddVar(gSASc, pSASD, "WITH_IN_ORG_LOGIN", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "WITH_IN_ORG_LOGIN", mLet_WITH_IN_ORG_LOGIN) Then GoTo BEFORE_EXIT
   End If
      
   If sAmphur_level = "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMPHUR_LEVEL", "N") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "AMPHUR_LEVEL", sAmphur_level) Then GoTo BEFORE_EXIT
   End If
      
   If mLet_STATUS = "" Then
      If Not SASDAddVar(gSASc, pSASD, "STATUS", "N") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "STATUS", mLet_STATUS) Then GoTo BEFORE_EXIT
   End If
   
   If mLet_ORDER_BY = "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", "C") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", mLet_ORDER_BY) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_SrhOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   Select Case val(sData)
      Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Invalid_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_DUPLICATE_DATA ' 1003
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(Duplicate_Data), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_DATA_NOT_FOUND ' 1004
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
         If ((MskOrg_id.Text <> gConstOrgFormat) And (txtOrgName.Text = "")) Then
            MskOrg_id.SetFocus
            Call SetHighLightMaskEdBox(MskOrg_id)
         ElseIf ((MskOrg_id.Text <> gConstOrgFormat) And (txtOrgName.Text <> "")) Then
            Call ClearField
            MskOrg_id.SetFocus
            Call SetHighLightMaskEdBox(MskOrg_id)
         End If
         GoTo BEFORE_EXIT
      Case RET_INVALID_PRECONDITION ' 1005
      Case RET_INVALID_DATABASE ' 1006
         gDetail = gSASc.SASDGetValue(rcode, "RET_MSG")
         Call MsgBox(GetMsg(edit_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Case RET_OVER_MAX_LIMIT_ROW ' 1007
   End Select
   
   
   'Output Data
   mCArray.Clear
   
   sData = SASDGetValue(gSASc, rcode, ROW_COUNT)
   RowCount = val(sData)
      
   out_ORG_ID = SASDGetValue(gSASc, rcode, "ORG_ID")
   out_ORG_CODE = SASDGetValue(gSASc, rcode, "ORG_CODE")
   out_ORG_SUBCODE = SASDGetValue(gSASc, rcode, "ORG_SUBCODE")
   out_ORG_NAME = SASDGetValue(gSASc, rcode, "ORG_NAME")
   out_ORG_CENTER = SASDGetValue(gSASc, rcode, "ORG_CENTER")
   out_ORG_LEVEL = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
   out_Status = SASDGetValue(gSASc, rcode, "STATUS")
   
   ReDim pData(CONST_COL_COUNT - 1) As String
      
   lng_ORG_ID = 1: lng_ORG_CODE = 1
   lng_ORG_SUBCODE = 1: lng_ORG_NAME = 1
   lng_ORG_CENTER = 1: lng_ORG_LEVEL = 1
   lng_Status = 1
      
   For i = 0 To RowCount - 1
                  
      pData(CONST_ORG_ID) = Trim$(GetParam(out_ORG_ID, lng_ORG_ID, blnEOF))
      pData(CONST_ORG_CODE) = Trim$(GetParam(out_ORG_CODE, lng_ORG_CODE, blnEOF))
      pData(CONST_ORG_SUBCODE) = Trim$(GetParam(out_ORG_SUBCODE, lng_ORG_SUBCODE, blnEOF))
      pData(CONST_ORG_FULL_CODE) = pData(CONST_ORG_CODE) & "-" & pData(CONST_ORG_SUBCODE)
      
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_ORG_CENTER) = Get_Mod_Name("ORG_CENTER", Trim$(GetParam(out_ORG_CENTER, lng_ORG_CENTER, blnEOF)))
      pData(CONST_ORG_LEVEL) = Get_Mod_Name("ORG_LEVEL", Trim$(GetParam(out_ORG_LEVEL, lng_ORG_LEVEL, blnEOF)))
      pData(CONST_STATUS) = Get_Mod_Name("STATUS", Trim$(GetParam(out_Status, lng_Status, blnEOF)))
      
      mCArray.Add pData
   Next i
    
   mCGridEX.Rebind
   
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

MySearchClick = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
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
   Set frmEMSS247 = Nothing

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
   If mCArray.ItemCount <> 0 Then
      mORG_ID = mCArray.Data(grdData.RowIndex(grdData.Row), CONST_ORG_ID)
      
      mORG_CODE = mCArray.Data(grdData.RowIndex(grdData.Row), CONST_ORG_CODE)
      mORG_SUBCODE = mCArray.Data(grdData.RowIndex(grdData.Row), CONST_ORG_SUBCODE)
      
      mORG_NAME = mCArray.Data(grdData.RowIndex(grdData.Row), CONST_ORG_NAME)
      mORG_CENTER = mCArray.Data(grdData.RowIndex(grdData.Row), CONST_ORG_CENTER)
      'mORG_TASK = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_TASK)
      mORG_LEVEL = mCArray.Data(grdData.RowIndex(grdData.Row), CONST_ORG_LEVEL)
      mStatus = mCArray.Data(grdData.RowIndex(grdData.Row), CONST_STATUS)
   
      MyChooseClick = True
      m_Cancel = False
      Call ClearField
      Call initGrid
      Me.Hide
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   ValidateData = False
   
   If MskOrg_id.Text = gConstOrgFormat And Trim$(txtOrgName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      MskOrg_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   sCode = ""
   sSubCode = ""
   
   If Trim$(MskOrg_id.Text) <> gConstOrgFormat Then
      If Not Validate_Org(MskOrg_id, , Label1.Caption) Then
         Call SetHighLightMaskEdBox(MskOrg_id)
         mLock.UnlockUI
         MskOrg_id.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not SplitOrgCode(Trim$(MskOrg_id.Text), sCode, sSubCode) Then
         Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         MskOrg_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub MskOrg_id_Change()
On Error GoTo ErrHandle
   
   mCArray.Clear
   mCGridEX.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_Change")
   Err.Raise gErrhandler.LastErrNo, "MskOrg_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskOrg_id_GotFocus()
On Error GoTo ErrHandle
   'Call SetHighLightMaskEdBox(MskOrg_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskOrg_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtOrgName_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEX.Rebind
   cmdChoose.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_Change")
   Err.Raise gErrhandler.LastErrNo, "txtOrgName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtOrgName_GotFocus()
On Error GoTo ErrHandle
      Call SetHighLightTextBox(txtOrgName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtOrgName_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Function SplitOrgCode(strTEMP As String, Optional ByRef strCode As String, Optional ByRef strSubCode As String) As Boolean
On Error GoTo ErrHandle

Dim i As Long

   SplitOrgCode = False

   sCode = ""
   sSubCode = ""
   
   '###-##
   i = InStr(strTEMP, "-")
   strCode = Left$(strTEMP, i - 1)
   strSubCode = Mid$(strTEMP, i + 1)
   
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
   Err.Raise gErrhandler.LastErrNo, "Validate_Org", gErrhandler.LastErrMsg
End Function

