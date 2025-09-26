VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS647s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาประเภทพัสดุ"
   ClientHeight    =   5715
   ClientLeft      =   3495
   ClientTop       =   2895
   ClientWidth     =   7020
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   7020
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   100
      TabIndex        =   3
      Top             =   5300
      Width           =   1230
   End
   Begin VB.TextBox txtProcuteMethodName 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   315
      Left            =   1560
      TabIndex        =   0
      Text            =   "วิธีการคัดเลือก"
      Top             =   135
      Width           =   5320
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5670
      TabIndex        =   1
      Top             =   5300
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4740
      Left            =   100
      TabIndex        =   4
      Top             =   540
      Width           =   6800
      _ExtentX        =   11986
      _ExtentY        =   8361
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
      FormatStyle(1)  =   "frmEMSS647s.frx":0000
      FormatStyle(2)  =   "frmEMSS647s.frx":015C
      FormatStyle(3)  =   "frmEMSS647s.frx":020C
      FormatStyle(4)  =   "frmEMSS647s.frx":02C0
      FormatStyle(5)  =   "frmEMSS647s.frx":0398
      FormatStyle(6)  =   "frmEMSS647s.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS647s.frx":0530
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "วิธีการจัดซื้อ/จัดจ้าง"
      Height          =   195
      Left            =   135
      TabIndex        =   2
      Top             =   195
      Width           =   1350
   End
End
Attribute VB_Name = "frmEMSS647s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULENAME = "frmEMSS647s"
Private Const FORM_TITLE = "ข้อมูลหมายเหตุประกอบการขอจัดซื้อ/จ้าง"
Private Const SCREEN_ID = "EMSS647s"
Private Const MODULE_NAME As String = "frmEMSS647s"

Private mavarData() As Variant
Private m_lMousePointer As Long

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mProcuteMethod As String
Private mProcuteMethodName As String
Private m_REMARK As String

Private m_blnChoose As Boolean
Private m_blnFromLoad As Boolean

Private Enum COL
    C_REMARK_ID
    C_REMARK_DESC
    C_PROCURE_METHOD
    C_PROCURE_METHOD_DESC

    C_COUNT
End Enum

'#############################################
'################## Property ###################
'############################################
Public Property Let gProcuteMethod(pProcuteMethod As String)
   mProcuteMethod = pProcuteMethod
End Property

Public Property Let gProcuteMethodName(pProcuteMethodName As String)
   mProcuteMethodName = pProcuteMethodName
End Property

Public Property Get gRemark() As String
   gRemark = m_REMARK
End Property

Public Property Get Choose() As Boolean
   Choose = m_blnChoose
End Property

'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
      
   If MyChooseClick Then Me.Hide
   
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

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   With grdData
      m_REMARK = mCArray(.row, COL.C_REMARK_DESC)
   End With

   m_blnChoose = True
   MyChooseClick = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   m_blnChoose = False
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

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   m_blnFromLoad = True

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   
   txtProcuteMethodName.Text = mProcuteMethodName
   
   If Not LoadData Then
      mCArray.Clear
      mCGridEx.Rebind
      cmdChoose.Enabled = False
      'GoTo BEFORE_EXIT
   Else
      cmdChoose.Enabled = True
      m_blnFromLoad = False
   End If
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Screen.MousePointer = m_lMousePointer
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS647s = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           Grid_Event
'------------------------------------------------------------------------------------------------
Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If gGrdHitTest Then
      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If MyChooseClick Then
         Me.Hide
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           TextBox_Event
'------------------------------------------------------------------------------------------------

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหมายเหตุ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุประกอบการขอจัดซื้อ/จ้าง", 25, jgexAlignLeft)
   m_TotalWidth = 30

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
   
   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbExclamation, "Error")
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "PROCURE_METHOD", mProcuteMethod) Then Call MsgBox("SASD AddVar Fail [PROCURE_METHOD]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", gSTATUS_OK) Then Call MsgBox("SASD AddVar Fail [STATUS]", vbExclamation, "Error"): GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_LstRemark", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) <> RET_OK And val(sData) <> RET_DATA_NOT_FOUND Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbExclamation, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   Rowcount = val(SASDGetValue(gSASc, rcode, row_count))
   If Rowcount <= 0 Then GoTo BEFORE_EXIT

   ReDim pData(COL.C_COUNT - 1) As String
   Set cls = New clsPipeData

   With cls
      If Not .init(gSASc, ColumnPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

      Call .SetValue(COL.C_REMARK_ID, "REMARK_ID")
      Call .SetValue(COL.C_REMARK_DESC, "REMARK_DESC")
      Call .SetValue(COL.C_PROCURE_METHOD, "PROCURE_METHOD")
      Call .SetValue(COL.C_PROCURE_METHOD_DESC, "PROCURE_METHOD_DESC")

      For i = 0 To Rowcount - 1
         pData(COL.C_REMARK_ID) = .GetValue(COL.C_REMARK_ID)
         pData(COL.C_REMARK_DESC) = .GetValue(COL.C_REMARK_DESC)
         pData(COL.C_PROCURE_METHOD) = .GetValue(COL.C_PROCURE_METHOD)
         pData(COL.C_PROCURE_METHOD_DESC) = .GetValue(COL.C_PROCURE_METHOD_DESC)

         mCArray.Add pData
      Next i
   End With

   mCGridEx.Rebind

   If Not gSASc.SASDFree(pSASD) Then
      MsgBox "SASD Free Error : " & gSASc.GetLastError
   End If
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

