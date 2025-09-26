VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB02 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลใบเบิกของ [frmEMSSB02]"
   ClientHeight    =   6240
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   7860
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   7860
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1335
      Left            =   30
      TabIndex        =   10
      Top             =   30
      Width           =   7815
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6480
         TabIndex        =   6
         Top             =   810
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6480
         TabIndex        =   5
         Top             =   360
         Width           =   1215
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5160
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   780
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2430
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   780
         Width           =   375
      End
      Begin EMS.SmartTextBox txtP20No 
         Height          =   315
         Left            =   1290
         TabIndex        =   0
         Top             =   360
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1290
         TabIndex        =   1
         Top             =   780
         Width           =   1095
         _ExtentX        =   1931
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
         Left            =   4020
         TabIndex        =   3
         Top             =   780
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   3420
         TabIndex        =   13
         Top             =   840
         Width           =   435
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         Height          =   195
         Left            =   150
         TabIndex        =   12
         Top             =   833
         Width           =   1035
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ใบเบิกเลขที่"
         Height          =   195
         Left            =   150
         TabIndex        =   11
         Top             =   420
         Width           =   1035
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6615
      TabIndex        =   9
      Top             =   5820
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5820
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4365
      Left            =   60
      TabIndex        =   7
      Top             =   1380
      Width           =   7770
      _ExtentX        =   13705
      _ExtentY        =   7699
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
      FormatStyle(1)  =   "frmEMSSB02.frx":0000
      FormatStyle(2)  =   "frmEMSSB02.frx":015C
      FormatStyle(3)  =   "frmEMSSB02.frx":020C
      FormatStyle(4)  =   "frmEMSSB02.frx":02C0
      FormatStyle(5)  =   "frmEMSSB02.frx":0398
      FormatStyle(6)  =   "frmEMSSB02.frx":0450
      FormatStyle(7)  =   "frmEMSSB02.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSB02.frx":0550
   End
End
Attribute VB_Name = "frmEMSSB02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSB02"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 20"
Private Const SCREEN_ID = "EMSSB02"
Public mLogin As Boolean
Private mLock As clsLockUI

Private Const CONST_F20_ID = 0 'รหัสอ้างอิงใบเบิกของ
Private Const CONST_F20_NO = 1 'ใบเบิกเลขที่
Private Const CONST_F20_DATE = 2 'วันที่จัดทำ
'Private Const CONST_BUY_DESCRIPTION = 3 'ซื้อ
'Private Const CONST_RECORD_COUNT = 4 'ศูนย์ที่อนุมัติ

Private Const CONST_SER_F20_ID = 0 'รหัสอ้างอิงใบเบิกของ
Private Const CONST_SER_F20_NO = 1 'ใบเบิกเลขที่
Private Const CONST_SER_F20_DATE = 2 'วันที่จัดทำ
'Private Const CONST_SER_BUY_DESCRIPTION = 3 'ซื้อ
'Private Const CONST_SER_RECORD_COUNT = 4 'ศูนย์ที่อนุมัติ

Dim mCArray As CgrdArray
Dim mCGridEX As CGridEX
Private Const CONST_COL_COUNT = 3
Dim mF20Id As String
Dim mF20No As String
Dim mF20Date As String
Dim mBuyDescription As String
Dim mRecordCount As String
Dim mPartType As String
Dim m_Cancel As Boolean


Public Property Let part_type(val As String)
   mPartType = val
End Property
Public Property Get gF20_Id() As String
   gF20_Id = mF20Id
End Property
Public Property Get gF20_NO() As String
   gF20_NO = mF20No
End Property
Public Property Get gF20_DATE() As String
   gF20_DATE = mF20Date
End Property
Public Property Get gBUY_DESCRIPTION() As String
   gBUY_DESCRIPTION = mBuyDescription
End Property
Public Property Get gRECORD_COUNT() As String
   gRECORD_COUNT = mRecordCount
End Property
Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property



Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   mCArray.Clear
   mCGridEX.DataClear
   mCGridEX.Rebind
   cmdSelect.Enabled = False
   mLock.UnlockUI
   txtP20No.SetFocus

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
      
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   If mCArray.ItemCount > 0 Then cmdSelect.Enabled = True
      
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mCArray.ItemCount <> 0 Then
         mF20Id = mCArray.data(grdData.rowIndex(grdData.row), CONST_F20_ID)
         mF20No = mCArray.data(grdData.rowIndex(grdData.row), CONST_F20_NO)
         mF20Date = mCArray.data(grdData.rowIndex(grdData.row), CONST_F20_DATE)
'         mBuyDescription = mCArray.data(grdData.rowIndex(grdData.row), CONST_BUY_DESCRIPTION)

      m_Cancel = False
      Unload Me
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SetButton_UI
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   cmdSelect.Enabled = False
   mskDate(0) = gConstMskDate
   mskDate(1) = gConstMskDate
   m_Cancel = True
   cmdSelect.Enabled = False

      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบเบิกเลขที่", 66, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 30, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซื้อ", 3, jgexAlignLeft)
m_TotalWidth = 100
   
Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
'    grdData.Columns(1).Width = 0
'    grdData.Columns(2).Width = 2505
'    grdData.Columns(3).Width = 1815
'    grdData.Columns(4).Width = 2835
   
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEX.InitObject(grdData, mCArray, , False)

mCGridEX.AutoSortColumn = False
mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg

End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   Call GridRebind(0)
   cmdSelect.Enabled = False

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_ExceptDate()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   Call GridRebind(0)

   cmdSelect.Enabled = False

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptDate")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pdata() As String
Dim sF20_DATE_FR As String
Dim sF20_DATE_TO As String
Dim sFormat As String
Dim lngRowCount As Long, lngColCount As Long
Dim sOrgCodeFrom As String
Dim sOrgCodeTo As String
Dim cls As clsPipeData

Dim i As Long

   LoadData = False

   mCArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", mPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F20_NO", txtP20No.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", sOrgCodeFrom) Then GoTo BEFORE_EXIT
   
   If mskDate(0).Text <> gConstMskDate Then
      sF20_DATE_FR = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "F20_DATE_FR", sF20_DATE_FR) Then GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> gConstMskDate Then
      sF20_DATE_TO = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSaSc, pSASD, "F20_DATE_TO", sF20_DATE_TO) Then GoTo BEFORE_EXIT
   ElseIf mskDate(1).Text = gConstMskDate And mskDate(0).Text <> gConstMskDate Then
      sF20_DATE_TO = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "F20_DATE_TO", sF20_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   ' Call Service
   If Not CallService(gSaSc, "E11_LstF20", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   lngRowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   lngColCount = SASDGetValue(gSaSc, rcode, "COL_COUNT")

   ReDim pdata(lngColCount - 1) As String

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, lngRowCount, lngColCount, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   
   Call cls.SetValue(CONST_SER_F20_ID, "F20_ID")
   Call cls.SetValue(CONST_SER_F20_NO, "F20_NO")
   Call cls.SetValue(CONST_SER_F20_DATE, "F20_DATE")
'   Call cls.SetValue(CONST_SER_BUY_DESCRIPTION, "BUY_DESCRIPTION")
   
   For i = 0 To lngRowCount - 1
      ReDim pdata(0 To lngColCount) As String

      pdata(CONST_F20_ID) = cls.GetValue(CONST_SER_F20_ID)
      pdata(CONST_F20_NO) = cls.GetValue(CONST_SER_F20_NO)
      pdata(CONST_F20_DATE) = ThaiDate(cls.GetValue(CONST_SER_F20_DATE))
'      pData(CONST_BUY_DESCRIPTION) = cls.GetValue(CONST_SER_BUY_DESCRIPTION)
      mCArray.Add pdata
   Next i

   mCGridEX.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
   mskDate(Index).SetFocus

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

Private Sub txtP20No_Change()
On Error GoTo ErrHandle
Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP20No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
   If Index = 0 Then
      mskDate(1) = gConstMskDate
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP20No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim sFormat As String

   ValidateData = False
     
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่จัดทำ", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate(1).Text, False, , "ถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ", " ถึง ", False, True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text = gConstMskDate Then
      mskDate(1).Text = mskDate(0).Text
   ElseIf mskDate(1).Text <> gConstMskDate And mskDate(0).Text = gConstMskDate Then
      mskDate(0).Text = mskDate(1).Text
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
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

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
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


