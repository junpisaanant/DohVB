VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS160 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6585
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6585
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      Height          =   285
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2385
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7785
      TabIndex        =   2
      Top             =   6165
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   6165
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5685
      Left            =   90
      TabIndex        =   1
      Top             =   420
      Width           =   9030
      _ExtentX        =   15928
      _ExtentY        =   10028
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS160.frx":0000
      FormatStyle(2)  =   "frmEMSS160.frx":015C
      FormatStyle(3)  =   "frmEMSS160.frx":020C
      FormatStyle(4)  =   "frmEMSS160.frx":02C0
      FormatStyle(5)  =   "frmEMSS160.frx":0398
      FormatStyle(6)  =   "frmEMSS160.frx":0450
      FormatStyle(7)  =   "frmEMSS160.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS160.frx":0550
   End
End
Attribute VB_Name = "frmEMSS160"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "เลือกคอลัมน์ที่ต้องการ"
Private Const MODULE_NAME = "frmEMSS160"
Private Const SCREEN_ID = "EMSS160"

Private mLock As clsLockUI
Private COL(15) As Boolean
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private iMode As Enum_ScrMode
Private m_Cancel As Boolean

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get GetColumn(Index As Long) As Boolean
   GetColumn = COL(Index)
End Property

Public Property Let SelectColumn(Index As Long)
   COL(Index) = True
End Property

Private Sub Check1_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim sel As Boolean
   sel = False
   
   For i = 1 To grdData.Rowcount
   If i = 16 Then
     Debug.Print ("16")
   End If
   
      grdData.row = i
      'grdData.value(1) = Check1.value = Checked
      If Check1.value = Checked Then
        grdData.value(1) = "-1"
        mCArray.data(i, 0) = "-1"
      Else
        grdData.value(1) = "0"
        mCArray.data(i, 0) = "0"
      End If
   Next i
   
   Dim j As Long
   Dim totCol As Integer
   If gCurrBudgetEquipType = "F" Then
        totCol = 15
   Else
        totCol = 11
   End If
   
   If Check1.value = Checked Then sel = True
   
   For j = 0 To totCol
      COL(j) = sel
   Next j
   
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray.ItemCount
        COL(i - 1) = mCArray.data(i, 0)
   Next i
    
   m_Cancel = False
   Unload Me
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_Cancel = True
   Unload Me
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
   
   m_Cancel = True
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Call modUtil.InitForm_Style(Me, False, False)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call initGrid
   Call InitForm_Style(Me, True, True)
   Call LoadData
   Call LoadSelectColumn
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS160 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call modUtil.Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อคอลัมน์", 4, jgexAlignLeft)
  
   m_TotalWidth = 6

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(3)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pData() As String

   ReDim pData(3) As String
   pData(0) = "0"
   pData(1) = "1"
   pData(2) = "รหัสศูนย์เครื่องจักรกลต้นสังกัด"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "2"
   pData(2) = "ชื่อศูนย์เครื่องจักรกลต้นสังกัด"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "3"
   pData(2) = "สถานะเครื่องจักรกล"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "4"
   pData(2) = "วันที่ของสถานะ"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "5"
   pData(2) = "ราคาซื้อหรือได้มา"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "6"
   pData(2) = "อายุการใช้งานมาตรฐาน"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "7"
   pData(2) = "ชั่วโมงการทำงานมาตรฐานต่อวัน"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "8"
   pData(2) = "เวลาเป้าหมายต่อปี"
   mCArray.Add pData
   
 
   pData(0) = "0"
   pData(1) = "9"
   pData(2) = "รหัสเครื่องจักรกล"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "10"
   pData(2) = "ชื่อประเภทเครื่องจักรกล"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "11"
   pData(2) = "รหัสกลุ่มเครื่องจักรกล"
   mCArray.Add pData
   
   pData(0) = "0"
   pData(1) = "12"
   pData(2) = "ชื่อกลุ่มเครื่องจักรกล"
   mCArray.Add pData
   
   If gCurrBudgetEquipType = "F" Then
         pData(0) = "0"
        pData(1) = "13"
        pData(2) = "ประเภทอัตราค่าเช่า"
        mCArray.Add pData
        
        pData(0) = "0"
        pData(1) = "14"
        pData(2) = "บัญชีค่าเช่า"
        mCArray.Add pData
        
        pData(0) = "0"
        pData(1) = "15"
        pData(2) = "ประเภทการเช่า"
        mCArray.Add pData
        
        pData(0) = "0"
        pData(1) = "16"
        pData(2) = "อัตราค่าเช่า (ขั้นที่ 1 ถึง 20)"
        mCArray.Add pData
   End If
  
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadSelectColumn()
On Error GoTo ErrHandle
Dim i As Long

'   Dim pData() As String
'
'   ReDim pData(3) As String
'   pData(0) = "0"
'   pData(1) = "1"
'   pData(2) = "รหัสศูนย์เครื่องจักรกลต้นสังกัด"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "2"
'   pData(2) = "ชื่อศูนย์เครื่องจักรกลต้นสังกัด"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "3"
'   pData(2) = "สถานะเครื่องจักรกล"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "4"
'   pData(2) = "วันที่ของสถานะ"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "5"
'   pData(2) = "ราคาซื้อหรือได้มา"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "6"
'   pData(2) = "อายุการใช้งานมาตรฐาน"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "7"
'   pData(2) = "ชั่วโมงการทำงานมาตรฐานต่อวัน"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "8"
'   pData(2) = "เวลาเป้าหมายต่อปี"
'   mCArray.Add pData
'
'
'   pData(0) = "0"
'   pData(1) = "9"
'   pData(2) = "รหัสเครื่องจักรกล"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "10"
'   pData(2) = "ชื่อประเภทเครื่องจักรกล"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "11"
'   pData(2) = "รหัสกลุ่มเครื่องจักรกล"
'   mCArray.Add pData
'
'   pData(0) = "0"
'   pData(1) = "12"
'   pData(2) = "ชื่อกลุ่มเครื่องจักรกล"
'   mCArray.Add pData
'
'   If gCurrBudgetEquipType = "F" Then
'         pData(0) = "0"
'        pData(1) = "13"
'        pData(2) = "ประเภทอัตราค่าเช่า"
'        mCArray.Add pData
'
'        pData(0) = "0"
'        pData(1) = "14"
'        pData(2) = "บัญชีค่าเช่า"
'        mCArray.Add pData
'
'        pData(0) = "0"
'        pData(1) = "15"
'        pData(2) = "ประเภทการเช่า"
'        mCArray.Add pData
'
'        pData(0) = "0"
'        pData(1) = "16"
'        pData(2) = "อัตราค่าเช่า (ขั้นที่ 1 ถึง 20)"
'        mCArray.Add pData
'   End If
'
'   mCGridEx.Rebind

   For i = 0 To UBound(COL)
        If COL(i) = True Then mCArray.data(i + 1, 0) = 1
   Next i
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadSelectColumn")
   Err.Raise gErrhandler.LastErrNo, "LoadSelectColumn", gErrhandler.LastErrMsg
End Function

Private Sub grdData_Click()
On Error GoTo ErrHandle
   Dim tmpRow As Long
   tmpRow = grdData.row
   If grdData.row = 16 And grdData.COL = 1 Then
      If mCArray.data(16, 0) = "0" Then
         mCArray.data(16, 0) = "-1"
         mCArray.data(15, 0) = "-1"
         mCArray.data(14, 0) = "-1"
         mCArray.data(13, 0) = "-1"
      Else
         mCArray.data(16, 0) = "0"
      End If
   ElseIf grdData.row = 15 And grdData.COL = 1 Then
      If mCArray.data(15, 0) = "0" Then
         mCArray.data(15, 0) = "-1"
         mCArray.data(14, 0) = "-1"
         mCArray.data(13, 0) = "-1"
      Else
         mCArray.data(16, 0) = "0"
         mCArray.data(15, 0) = "0"
      End If
   ElseIf grdData.row = 14 And grdData.COL = 1 Then
      If mCArray.data(14, 0) = "0" Then
         mCArray.data(14, 0) = "-1"
         mCArray.data(13, 0) = "-1"
      Else
         mCArray.data(16, 0) = "0"
         mCArray.data(15, 0) = "0"
         mCArray.data(14, 0) = "0"
      End If
   ElseIf grdData.row = 13 And grdData.COL = 1 Then
      If mCArray.data(14, 0) = "-1" Then
         mCArray.data(16, 0) = "0"
         mCArray.data(15, 0) = "0"
         mCArray.data(14, 0) = "0"
         mCArray.data(13, 0) = "0"
      End If
   End If
   mCGridEx.Rebind
   grdData.row = tmpRow
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
