VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS3152 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6960
   ClientLeft      =   930
   ClientTop       =   2145
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6960
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Left            =   7260
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   120
      Width           =   300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   6120
      TabIndex        =   4
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   4680
      TabIndex        =   3
      Top             =   6600
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   6015
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   10610
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS3152.frx":0000
      Column(2)       =   "frmEMSS3152.frx":0150
      Column(3)       =   "frmEMSS3152.frx":0270
      Column(4)       =   "frmEMSS3152.frx":0378
      Column(5)       =   "frmEMSS3152.frx":0488
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS3152.frx":0598
      FormatStyle(2)  =   "frmEMSS3152.frx":0678
      FormatStyle(3)  =   "frmEMSS3152.frx":07D4
      FormatStyle(4)  =   "frmEMSS3152.frx":0884
      FormatStyle(5)  =   "frmEMSS3152.frx":0938
      FormatStyle(6)  =   "frmEMSS3152.frx":0A10
      ImageCount      =   0
      PrinterProperties=   "frmEMSS3152.frx":0AC8
   End
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Left            =   5940
      TabIndex        =   0
      Top             =   120
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.Label lblDate 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่เริ่มใช้เงินเดือนใหม่"
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   4140
      TabIndex        =   5
      Top             =   120
      Width           =   1815
   End
End
Attribute VB_Name = "frmEMSS3152"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 7
Private Const CONST_NO = 0
Private Const CONST_CARD_ID = 1
Private Const CONST_FIRSTNAME = 2
Private Const CONST_LASTNAME = 3
Private Const CONST_SALARY = 4
Private Const CONST_NEW_SALARY = 5
Private Const CONST_ENGINEER_ID = 6

Private mRecordCount As Long

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS3152"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "บันทึกรายชื่อช่าง/เงินเดือน"

'Service Variable
Private Const CONST_SERVICE_OPTION = "1"

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If MsgBox("ต้องการยกเลิกการปรับเงินเดือน ใช่หรือไม่", vbYesNo + vbDefaultButton2 + vbQuestion, MSG_TITLE_QUESTION & "การยกเลิก") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If MsgBox("ต้องการบันทึกการปรับเงินเดือน ใช่หรือไม่", vbYesNo + vbQuestion, MSG_TITLE_QUESTION & "การบันทึก") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not InsertSalaryAll Then
      GoTo BEFORE_EXIT
   End If
   
   Call frmEMSS315.ListSalary
   
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function InsertSalaryAll() As Boolean
On Error GoTo ErrHandle

   InsertSalaryAll = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim i As Long
   Dim strNewSalary As String
   Dim strID As String
   Dim lngCode As Long
   Dim strMsg As String
   Dim lngRowCount As Long

   InsertSalaryAll = False
   
   strServiceName = "E3_InsSalaryAll"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "START_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      strNewSalary = Trim$(mCArray.data(grdData.RowIndex(i), CONST_NEW_SALARY))
      If Len(strNewSalary) > 0 Then
         If val(strNewSalary) > 0 Then
         
            strNewSalary = Format$(strNewSalary, "0.00")
            
            If Len(strNewSalary) > 17 Then
               gDetail = "ชื่อ " & mCArray.data(grdData.RowIndex(i), CONST_FIRSTNAME) & _
                         "  " & _
                         "นามสกุล " & mCArray.data(grdData.RowIndex(i), CONST_LASTNAME)
               MsgBox GetMsg(Invalid_Data, "เงินเดือนที่ปรับ ลำดับที่ " & CStr(i) & " "), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.enabled = True
               If grdData.enabled Then
                  grdData.row = i
                  grdData.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            strID = mCArray.data(grdData.RowIndex(i), CONST_ENGINEER_ID)
            lngRowCount = lngRowCount + 1
            
            If Not SASDAddVar_Array(gSASc, lngSin, "SALARY", strNewSalary, lngRowCount - 1) Then
               GoTo BEFORE_EXIT
            End If
            If Not SASDAddVar_Array(gSASc, lngSin, "ENGINEER_ID", strID, lngRowCount - 1) Then
               GoTo BEFORE_EXIT
            End If
            
         End If
      End If
   Next i
   
   If lngRowCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ROW_COUNT", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout, lngCode, strMsg) Then
      If lngCode = RET_DUPLICATE_DATA Then
         strMsg = gSASc.SASDGetValue(lngSout, "DUP_ENGINEER_ID")
         Call SetFocusGrid(strMsg)
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertSalaryAll = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertSalaryAll")
   err.Raise gErrhandler.LastErrNo, "InsertSalaryAll", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle


   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

    'txtDate.Text = GetCalendarDate(txtDate.Text)
    Call ClickCalendar(mskDate)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-P"
   Me.tag = mScreenNo
   cmdSave.tag = "SAVE"

   Call InitForm_Style(Me)
   Call InitGrid
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   If Not ListSalaryAll Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount = 0 Then
      cmdSave.enabled = False
   End If
   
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

Private Function ListSalaryAll() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strID As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   ListSalaryAll = False
   
   strServiceName = "E3_LstSalaryAll"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "FROM_ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_ENGINEER_ID) = SASDGetValue(gSASc, lngSout, "ENGINEER_ID")
   aString(CONST_CARD_ID) = SASDGetValue(gSASc, lngSout, "CARD_ID")
   aString(CONST_FIRSTNAME) = SASDGetValue(gSASc, lngSout, "FIRSTNAME")
   aString(CONST_LASTNAME) = SASDGetValue(gSASc, lngSout, "LASTNAME")
   aString(CONST_SALARY) = SASDGetValue(gSASc, lngSout, "SALARY")
   
   For i = 0 To mRecordCount - 1
   
      pData(CONST_NO) = CStr(i + 1)
      pData(CONST_ENGINEER_ID) = GetParam(aString(CONST_ENGINEER_ID), aStart(CONST_ENGINEER_ID), aEof(CONST_ENGINEER_ID))
      pData(CONST_CARD_ID) = FormatMask(GetParam(aString(CONST_CARD_ID), aStart(CONST_CARD_ID), aEof(CONST_CARD_ID)), gConstCardIDMask)
      pData(CONST_FIRSTNAME) = GetParam(aString(CONST_FIRSTNAME), aStart(CONST_FIRSTNAME), aEof(CONST_FIRSTNAME))
      pData(CONST_LASTNAME) = GetParam(aString(CONST_LASTNAME), aStart(CONST_LASTNAME), aEof(CONST_LASTNAME))
      pData(CONST_SALARY) = Format$(GetParam(aString(CONST_SALARY), aStart(CONST_SALARY), aEof(CONST_SALARY)), "#,###0.00")
      pData(CONST_NEW_SALARY) = ""
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   ListSalaryAll = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListSalaryAll")
   err.Raise gErrhandler.LastErrNo, "ListSalaryAll", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัตรประชาชน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "นามสกุล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เงินเดือนปัจจุบัน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "เงินเดือนที่ปรับ", 2, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ENGINEER_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   'mCGridEx.ColumnFormat(CONST_NEW_SALARY + 1) = cfNumberFloat
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True
   
   grdData.Columns(CONST_NEW_SALARY + 1).MaxLength = 17
   Call mCGridEx.Prompt_Clear
   Call mCGridEx.Prompt_Add(CONST_NEW_SALARY + 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS3152 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngUpdCount As Long
   Dim strNewSalary As String

   ValidateData = False
   
   If Not Validate_Date_MaskEd(mskDate, "วันที่เริ่มเงินเดืนใหม่", True) Then
      Me.enabled = True
      If mskDate.enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      strNewSalary = Trim$(mCArray.data(grdData.RowIndex(i), CONST_NEW_SALARY))
      If Len(strNewSalary) > 0 Then
         If val(strNewSalary) > 0 Then
            lngUpdCount = lngUpdCount + 1
            Exit For
         End If
      End If
   Next i
   If lngUpdCount = 0 Then
      MsgBox GetMsg(Missing_Data, "เงินเดือนที่ปรับ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If grdData.enabled And mCArray.ItemCount > 0 Then
         grdData.row = 1
         grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   Dim str As String
   
   'str = mCArray.data(grdData.RowIndex(grdData.Row), CONST_NEW_SALARY)
   str = grdData.value(CONST_NEW_SALARY + 1)
   KeyAscii = FloatKey(KeyAscii, str)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetFocusGrid(pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   lngResult = mCArray.FindItem(CONST_ENGINEER_ID, pID)
   If lngResult > 0 Then
      grdData.row = lngResult
      Me.enabled = True
      If grdData.enabled Then
         grdData.SetFocus
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Validate(Cancel As Boolean)
On Error GoTo ErrHandle

   grdData.Update
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Validate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

