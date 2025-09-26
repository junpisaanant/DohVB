VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS416s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหา เอกสารปรับปรุงสินทรัพย์ กลุ่มเครื่องจักรกล กรณีซ่อมปรับปรุงสภาพ [ACCS161s]"
   ClientHeight    =   6330
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9990
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6330
   ScaleWidth      =   9990
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9915
      Begin VB.ComboBox cboDocStatus 
         Height          =   315
         Left            =   5985
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   630
         Width           =   2000
      End
      Begin VB.CommandButton cmdFindDohNo 
         Caption         =   "..."
         Height          =   315
         Left            =   7395
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   1
         Left            =   4410
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   0
         Left            =   2475
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   630
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8520
         TabIndex        =   4
         Top             =   210
         Width           =   1230
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8520
         TabIndex        =   3
         Top             =   630
         Width           =   1230
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1305
         TabIndex        =   7
         Top             =   630
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3240
         TabIndex        =   8
         Top             =   630
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1305
         TabIndex        =   9
         Top             =   270
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   315
         Left            =   5985
         TabIndex        =   16
         Top             =   270
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         Height          =   195
         Left            =   5400
         TabIndex        =   18
         Top             =   690
         Width           =   465
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   2955
         TabIndex        =   13
         Top             =   690
         Width           =   180
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   390
         TabIndex        =   12
         Top             =   690
         Width           =   840
      End
      Begin VB.Label lblRegDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4305
         TabIndex        =   11
         Top             =   330
         Width           =   1560
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   345
         TabIndex        =   10
         Top             =   330
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   5900
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8685
      TabIndex        =   0
      Top             =   5900
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4600
      Left            =   0
      TabIndex        =   14
      Top             =   1200
      Width           =   9915
      _ExtentX        =   17489
      _ExtentY        =   8123
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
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
      FormatStyle(1)  =   "frmACCS416s.frx":0000
      FormatStyle(2)  =   "frmACCS416s.frx":015C
      FormatStyle(3)  =   "frmACCS416s.frx":020C
      FormatStyle(4)  =   "frmACCS416s.frx":02C0
      FormatStyle(5)  =   "frmACCS416s.frx":0398
      FormatStyle(6)  =   "frmACCS416s.frx":0450
      FormatStyle(7)  =   "frmACCS416s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS416s.frx":0550
   End
End
Attribute VB_Name = "frmACCS416s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS416s"
Private Const SCREEN_ID = "ACCS416s"
Private Const TITLE_NAME = "ค้นหา  เอกสารปรับปรุงสินทรัพย์ กลุ่มเครื่องจักรกล กรณีซ่อมปรับปรุงสภาพ"

Private Enum col
   C_DOC_NO
   C_DOC_DATE
   C_DOH_NO
   C_DOC_STATUS
   C_REMARK
   C_ADJ_OVERHAUL_ID
   C_COUNT
End Enum

Private mDocNo As String
Private m_Cancel As Boolean
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
        SelectCancel = m_Cancel
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get P_DOC_NO() As String
On Error GoTo ErrHandle
        P_DOC_NO = mDocNo
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearField
   mCArray.Clear
   mCGridEX.Rebind
   mLock.UnlockUI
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

   If mCArray.ItemCount <> 0 Then
      m_Cancel = False
      Unload Me
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdChoose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   Call ClearField
   
   txtDocNo.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   m_Cancel = True
   Unload Me
   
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

Private Sub cmdFindDohNo_Click()
On Error GoTo ErrHandle

   If Not OnClickSearchDohNO(mskDohNo) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If Not validateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   If grdData.rowCount <= 0 Then
      grdData.Enabled = False
      cmdSelect.Enabled = False
   Else
      grdData.Enabled = True
      cmdSelect.Enabled = True
   End If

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

Private Function validateData() As Boolean
On Error GoTo ErrHandle
Dim enErrType As Enum_ErrorType
validateData = False
   
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDocDate.Caption & "(จาก)", lblDocDate.Caption & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   

validateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   mDocNo = mCArray(grdData.row, col.C_DOC_NO)
   m_Cancel = False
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Dim errcode As Long
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call CenterForm(Me)
   Call InitCtrlProperty
   If grdData.rowCount <= 0 Then
      grdData.Enabled = False
      cmdSelect.Enabled = False
   Else
      grdData.Enabled = True
      cmdSelect.Enabled = True
   End If
   
    cboDocStatus.Clear
    cboDocStatus.AddItem ("ทั้งหมด")
    cboDocStatus.AddItem ("ส่งข้อมูล (รอการยืนยัน)")
    cboDocStatus.AddItem ("ยืนยันปรับปรุงแล้ว")
    cboDocStatus.AddItem ("ไม่อนุมัติให้ปรับปรุง")
    cboDocStatus.listindex = 0
   
   m_Cancel = True
   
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

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim tabIndex As Integer

   Call SetSmartTextBoxProperty(txtDocNo, tabIndex, , , gMaxLengthDocNo)
   
   Call SetMskEdBoxProperty(mskDate(0), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(0), tabIndex)
   
   Call SetMskEdBoxProperty(mskDate(1), tabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(1), tabIndex)
   
   Call SetMskEdBoxProperty(mskDohNo, tabIndex, gConstMachineMask9)
   Call SetCtrlProperty(cmdFindDohNo, tabIndex)
   
   Call SetCtrlProperty(cboDocStatus, tabIndex)
   
   Call SetCtrlProperty(cmdSearch, tabIndex)
   Call SetCtrlProperty(cmdClear, tabIndex)
   
   Call SetCtrlProperty(grdData, tabIndex)
   
   Call SetCtrlProperty(cmdSelect, tabIndex)
   Call SetCtrlProperty(cmdExit, tabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, True, True, True)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เครื่องจักรกล", 5, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาเหตุที่ปรับปรุง", 5, jgexAlignLeft)

m_TotalWidth = 22
   
Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 100)

Call mCArray.init(col.C_COUNT)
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
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
      
   Call ClearGrid
   cboDocStatus.listindex = 0
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      cmdSelect.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS410s = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim pData() As String
Dim cls As clsPipeData
Dim i As Long
LoadData = False

Dim sDohno As String
Dim sDocNo As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sRegDocDateFr As String
Dim sRegDocDateTo As String
Dim sServiceName As String
Dim sStatus As String

   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A4_SrhAdjOverhaul"
   
   sDocNo = Trim$(txtDocNo.Text)
   sDocDateFr = DateDMY2YMD(mskDate(0).Text)
   sDocDateTo = DateDMY2YMD(mskDate(1).Text)
   sDohno = IIf(mskDohNo.Text = gConstMachineFormat9, "", Unformat_DOH_NO(mskDohNo.Text))
    
    sStatus = ""
    Select Case cboDocStatus.listindex
        Case 1: sStatus = "S"
        Case 2: sStatus = "C"
        Case 3: sStatus = "N"
    End Select

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_LIKE", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", sDocDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDohno) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", sStatus) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(col.C_COUNT) As String

   With cls

      Call .init(gSaSc, columnpipe, rowCount, col.C_COUNT, rcode)
      Call .SetValue(col.C_DOC_NO, "DOC_NO")
      Call .SetValue(col.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(col.C_DOH_NO, "DOH_NO")
      Call .SetValue(col.C_DOC_STATUS, "DOC_STATUS")
      Call .SetValue(col.C_REMARK, "REMARK")
      Call .SetValue(col.C_ADJ_OVERHAUL_ID, "ADJ_OVERHAUL_ID")

      For i = 0 To rowCount - 1
         pData(col.C_DOC_NO) = .GetValue(col.C_DOC_NO)
         pData(col.C_DOC_DATE) = ThaiDate(.GetValue(col.C_DOC_DATE))
         pData(col.C_DOH_NO) = Format_Machine(.GetValue(col.C_DOH_NO))

         pData(col.C_DOC_STATUS) = .GetValue(col.C_DOC_STATUS)
         If pData(col.C_DOC_STATUS) = A4_DOC_STATUS_C Then
            pData(col.C_DOC_STATUS) = A4_DOC_STATUS_C_DESC
         ElseIf pData(col.C_DOC_STATUS) = A4_DOC_STATUS_O Then
            pData(col.C_DOC_STATUS) = A4_DOC_STATUS_O_DESC
         ElseIf pData(col.C_DOC_STATUS) = A4_DOC_STATUS_S Then
            pData(col.C_DOC_STATUS) = A4_DOC_STATUS_S_DESC
         ElseIf pData(col.C_DOC_STATUS) = A4_DOC_STATUS_N Then
            pData(col.C_DOC_STATUS) = A4_DOC_STATUS_N_DESC
         End If

         pData(col.C_REMARK) = .GetValue(col.C_REMARK)
         pData(col.C_ADJ_OVERHAUL_ID) = .GetValue(col.C_ADJ_OVERHAUL_ID)
         mCArray.Add pData
      Next i
   End With
   
   Set cls = Nothing
   mCGridEX.Rebind

LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   mDocNo = mCArray(grdData.row, col.C_DOC_NO)
   m_Cancel = False
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDohNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


