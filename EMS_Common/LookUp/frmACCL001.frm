VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCL001 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการลงบัญชี [ACCS204]"
   ClientHeight    =   5250
   ClientLeft      =   105
   ClientTop       =   780
   ClientWidth     =   10425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5250
   ScaleWidth      =   10425
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8910
      TabIndex        =   4
      Top             =   4830
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   4830
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   4770
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   10400
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   375
         Left            =   8910
         TabIndex        =   2
         Top             =   3915
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDescription 
         Height          =   735
         Left            =   1920
         TabIndex        =   1
         Top             =   3915
         Width           =   6945
         _ExtentX        =   12250
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   500
         MultiLine       =   -1  'True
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
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   120
         TabIndex        =   0
         Top             =   120
         Width           =   10120
         _ExtentX        =   17859
         _ExtentY        =   6588
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCL001.frx":0000
         FormatStyle(2)  =   "frmACCL001.frx":00E0
         FormatStyle(3)  =   "frmACCL001.frx":023C
         FormatStyle(4)  =   "frmACCL001.frx":02EC
         FormatStyle(5)  =   "frmACCL001.frx":03A0
         FormatStyle(6)  =   "frmACCL001.frx":0478
         FormatStyle(7)  =   "frmACCL001.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCL001.frx":0550
      End
      Begin VB.Label lblDetail 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการลงบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   3930
         Width           =   1590
      End
   End
End
Attribute VB_Name = "frmACCL001"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCL001"
Private Const SCREEN_ID = "ACCL001"
Private Const TITLE_NAME = "ข้อมูลการลงบัญชี"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private bCancel As Boolean
Private frmType As Integer
Private pSASD As Long
Private rcode As Long
Private bNormalJournal As Enum_ClsAcc_ServiceName
Private bLoadCOmplete As Boolean
Private mJournalDesc() As String
Private mJournalDate() As String
Private mJournalGroup() As String
Private mJrBudgetYear() As String
Private mEfType() As String
Private countGroup As Long

Private Enum COL
   JOURNAL_DATE = 0
   JOURNAL_DETAIL
   acc_code
   DR_AMT
   CR_AMT
   ACC_ID
   JOURNAL_DESCRIPTION
   acc_name
   JOURNAL_GROUP
   status
   JR_FLAG
   JR_AMT
   JR_BUDGET_YEAR
   count
End Enum

Private m_OPTION_STATUS As Boolean

Public Property Get gMARRAY() As CgrdArray
   Call CloneCGridArray(mCArray, gMARRAY)
End Property

Public Property Get gJOURNAL_DATE() As String()
   gJOURNAL_DATE = mJournalDate
End Property

Public Property Get gJOURNAL_DESC() As String()
   gJOURNAL_DESC = mJournalDesc
End Property

Public Property Get gJOURNAL_GROUP() As String()
   gJOURNAL_GROUP = mJournalGroup
End Property

Public Property Get gJR_BUDGET_YEAR() As String()
   gJR_BUDGET_YEAR = mJrBudgetYear
End Property

Public Property Get gEF_TYPE() As String()
   gEF_TYPE = mEfType
End Property

Public Property Let JournalNormal(Val As Enum_ClsAcc_ServiceName)
   bNormalJournal = Val
End Property

Public Property Get LoadComplete() As Boolean
   LoadComplete = bLoadCOmplete
End Property

Public Property Get Cancel() As Boolean
   Cancel = bCancel
End Property

Public Property Let SASD(Val As Long)
   pSASD = Val
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

'================================= Sub Program ==================================

Public Sub SetForm(Index As Integer)
   frmType = Index
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle
   
   bCancel = True
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)


      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 3, jgexAlignRight)
   
      m_TotalWidth = 14
      Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   
      grdData.Columns(1).Width = 1125
      grdData.Columns(2).Width = 4425
      grdData.Columns(3).Width = 1140
      grdData.Columns(4).Width = 1400
      grdData.Columns(5).Width = 1400

      Call mCArray.Init(COL.count)
      
      Call mCGridEx.InitObject(grdData, mCArray, , False)


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   
   
   If Not AccValidate_Lengh(Trim$(txtDescription.Text), "รายละเอียดการลงบัญชี", 1, 500, True) Then
      mLock.UnlockUI
      txtDescription.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call UpdateJournalDescription
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Dim i As Long
   Dim count As Long
   ReDim mJournalDesc(countGroup) As String
   ReDim mJournalDate(countGroup) As String
   ReDim mJournalGroup(countGroup) As String
'   ReDim mJrBudgetYear(countGroup) As String
   count = 1
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, COL.JOURNAL_DATE) <> "" Then
         mJournalDesc(count) = mCArray(i, COL.JOURNAL_DESCRIPTION)
         mJournalDate(count) = mCArray(i, COL.JOURNAL_DATE)
         mJournalGroup(count) = mCArray(i, COL.JOURNAL_GROUP)
'         mJrBudgetYear(count) = mCArray(i, COL.JR_BUDGET_YEAR)
         count = count + 1
      End If
   Next i
   
   Call CallSASDFree(gSaSc, pSASD, rcode)
   bCancel = False
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
      
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadData
   bFromLoad = True
   bCancel = True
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

'================================= Button =================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetDataSend(rcode As Long) As Boolean
On Error GoTo ErrHandle
Dim RowCount As Long
Dim rowcount2 As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim i As Long
Dim j As Long
Dim bNewGroup As Boolean
Dim oldType As String
Dim OldJournalGroup As String
RowCount = Val(gSaSc.SASDGetValue(rcode, "REORD_COUNT"))
   
   Set cls = New clsPipeData
   
   
   mCArray.Clear
   bNewGroup = True
   countGroup = 0
   For i = 0 To RowCount - 1
      ReDim Preserve mEfType(i + 1) As String
      ReDim Preserve mJournalDate(i + 1) As String
      ReDim Preserve mJrBudgetYear(i + 1) As String
      mEfType(i + 1) = gSaSc.SASDGetValue(rcode, "EF_TYPE[" & i & "]")
      mJournalDate(i + 1) = gSaSc.SASDGetValue(rcode, "JOURNAL_DATE[" & i & "]")
      
      If bNormalJournal = A2_LstSendJR Then
        mJrBudgetYear(i + 1) = gSaSc.SASDGetValue(rcode, "JR_BUDGET_YEAR[" & i & "]")
      End If
      
      rowcount2 = Val(gSaSc.SASDGetValue(rcode, "REORD_COUNT[" & i & "]"))
      If Not cls.Init(gSaSc, RowPipe, rowcount2, COL.count, rcode) Then GoTo BEFORE_EXIT
      For j = 0 To rowcount2 - 1
         
         Call cls.SetValue(j, "RECORD[" & i & "]")
         ReDim pData(COL.count) As String
   
         pData(COL.ACC_ID) = cls.GetValue(j)
         pData(COL.acc_code) = cls.GetValue(j)
         pData(COL.acc_name) = cls.GetValue(j)
         pData(COL.DR_AMT) = cls.GetValue(j)
         pData(COL.CR_AMT) = cls.GetValue(j)
         
         pData(COL.JOURNAL_DESCRIPTION) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION[" & i & "]")
         pData(COL.JOURNAL_DATE) = ThaiDate(mJournalDate(i + 1))
         pData(COL.JOURNAL_GROUP) = i
         
         If bNormalJournal = A2_LstSendJR Then
            pData(COL.JR_BUDGET_YEAR) = mJrBudgetYear(i + 1)
         End If
         
         If pData(COL.DR_AMT) <> "0" Then
            pData(COL.DR_AMT) = Format_Money(pData(COL.DR_AMT))
            pData(COL.CR_AMT) = ""
            pData(COL.JR_FLAG) = "D"
            If oldType = "D" Then
               bNewGroup = False
            Else
               bNewGroup = True
            End If
         Else
            pData(COL.JR_FLAG) = "C"
            pData(COL.DR_AMT) = ""
            pData(COL.CR_AMT) = Format_Money(pData(COL.CR_AMT))
            If oldType = "C" Then
               bNewGroup = False
            Else
               bNewGroup = True
            End If
         End If
               
         If OldJournalGroup <> pData(COL.JOURNAL_GROUP) Then
            countGroup = countGroup + 1
         Else
            pData(COL.JOURNAL_DATE) = ""
         End If
   
         pData(COL.JOURNAL_DETAIL) = Format_Cr_Dr(pData(COL.acc_name), pData(COL.JR_FLAG), bNewGroup)
         
         oldType = pData(COL.JR_FLAG)
         OldJournalGroup = pData(COL.JOURNAL_GROUP)
         mCArray.Add pData
      Next j
      
      ReDim pData2(COL.count) As String
      pData2(COL.JOURNAL_DETAIL) = pData(COL.JOURNAL_DESCRIPTION)
      pData2(COL.JOURNAL_DESCRIPTION) = pData(COL.JOURNAL_DESCRIPTION)
      pData2(COL.JOURNAL_DATE) = pData(COL.JOURNAL_DATE)
      pData2(COL.JR_BUDGET_YEAR) = pData(COL.JR_BUDGET_YEAR)
      pData2(COL.JOURNAL_GROUP) = pData(COL.JOURNAL_GROUP)
      mCArray.Add pData2
   
   Next i

   mCGridEx.Rebind

   bLoadCOmplete = True
   GetDataSend = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataSend")
   err.Raise gErrhandler.LastErrNo, "GetDataSend", gErrhandler.LastErrMsg
End Function

Private Function GetDataAdjustBankBalanceJR(rcode As Long) As Boolean
On Error GoTo ErrHandle
Dim RowCount As Long
Dim rowcount2 As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim i As Long
Dim j As Long
Dim bNewGroup As Boolean
Dim oldType As String
Dim OldJournalGroup As String
RowCount = Val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   
   Set cls = New clsPipeData
   
   
   mCArray.Clear
   bNewGroup = True
   countGroup = 0
   
   For i = 0 To RowCount - 1
      ReDim Preserve mEfType(i + 1) As String
      ReDim Preserve mJournalDate(i + 1) As String
      ReDim Preserve mJournalGroup(i + 1) As String
      mEfType(i + 1) = gSaSc.SASDGetValue(rcode, "EF_TYPE[" & i & "]")
      mJournalDate(i + 1) = gSaSc.SASDGetValue(rcode, "JOURNAL_DATE[" & i & "]")
      mJournalGroup(i + 1) = gSaSc.SASDGetValue(rcode, "JOURNAL_GROUP[" & i & "]")
      rowcount2 = Val(gSaSc.SASDGetValue(rcode, "REC_COUNT[" & i & "]"))
      If Not cls.Init(gSaSc, RowPipe, rowcount2, COL.count, rcode) Then GoTo BEFORE_EXIT
      
      For j = 0 To rowcount2 - 1
         
         Call cls.SetValue(j, "REC_COUNT[" & i & "]")
         ReDim pData(COL.count) As String
   
         pData(COL.ACC_ID) = cls.GetValue(j)
         pData(COL.acc_code) = cls.GetValue(j)
         pData(COL.acc_name) = cls.GetValue(j)
         pData(COL.DR_AMT) = cls.GetValue(j)
         pData(COL.CR_AMT) = cls.GetValue(j)
         
         pData(COL.JOURNAL_DESCRIPTION) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION[" & i & "]")
         pData(COL.JOURNAL_DATE) = ThaiDate(mJournalDate(i + 1))
         pData(COL.JOURNAL_GROUP) = mJournalGroup(i + 1)
               
         If pData(COL.DR_AMT) <> "0" Then
            pData(COL.DR_AMT) = Format_Money(pData(COL.DR_AMT))
            pData(COL.CR_AMT) = ""
            pData(COL.JR_FLAG) = "D"
            If oldType = "D" Then
               bNewGroup = False
            Else
               bNewGroup = True
            End If
         Else
            pData(COL.JR_FLAG) = "C"
            pData(COL.DR_AMT) = ""
            pData(COL.CR_AMT) = Format_Money(pData(COL.CR_AMT))
            If oldType = "C" Then
               bNewGroup = False
            Else
               bNewGroup = True
            End If
         End If
               
         If OldJournalGroup <> pData(COL.JOURNAL_GROUP) Then
            countGroup = countGroup + 1
         Else
            pData(COL.JOURNAL_DATE) = ""
         End If
   
         pData(COL.JOURNAL_DETAIL) = Format_Cr_Dr(pData(COL.acc_name), pData(COL.JR_FLAG), bNewGroup)
         
         oldType = pData(COL.JR_FLAG)
         OldJournalGroup = pData(COL.JOURNAL_GROUP)
         mCArray.Add pData
      Next j
      
      ReDim pData2(COL.count) As String
      pData2(COL.JOURNAL_DETAIL) = pData(COL.JOURNAL_DESCRIPTION)
      pData2(COL.JOURNAL_DESCRIPTION) = pData(COL.JOURNAL_DESCRIPTION)
      pData2(COL.JOURNAL_DATE) = pData(COL.JOURNAL_DATE)
      pData2(COL.JOURNAL_GROUP) = pData(COL.JOURNAL_GROUP)
      mCArray.Add pData2
   
   Next i

   mCGridEx.Rebind

   bLoadCOmplete = True
   GetDataAdjustBankBalanceJR = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataAdjustBankBalanceJR")
   err.Raise gErrhandler.LastErrNo, "GetDataAdjustBankBalanceJR", gErrhandler.LastErrMsg
End Function

Private Function GetDataReciept(rcode As Long) As Boolean
On Error GoTo ErrHandle
  Dim RowCount As Long
  Dim rowcount2 As Long
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim bNewGroup As Boolean
   Dim oldType As String
   Dim OldJournalGroup As String
   RowCount = Val(gSaSc.SASDGetValue(rcode, "REORD_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT

   mCArray.Clear
   bNewGroup = True
   countGroup = 0
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")
      ReDim pData(COL.count) As String
      ReDim Preserve mEfType(i + 1) As String
      mEfType(i + 1) = gSaSc.SASDGetValue(rcode, "EF_TYPE")

'"SELECT MD.ACC_ID, AC.ACC_CODE,  AC.ACC_NAME, "
'"TO_NUMBER (:RCP_AMT) AS DR_AMT, 0 AS CR_AMT "

      pData(COL.ACC_ID) = cls.GetValue(i)
      pData(COL.acc_code) = cls.GetValue(i)
      pData(COL.acc_name) = cls.GetValue(i)
      pData(COL.DR_AMT) = cls.GetValue(i)
      pData(COL.CR_AMT) = cls.GetValue(i)

      pData(COL.JOURNAL_DESCRIPTION) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION")
      pData(COL.JOURNAL_DATE) = ThaiDate(gSaSc.SASDGetValue(rcode, "JOURNAL_DATE"))
      pData(COL.JOURNAL_GROUP) = "1"

      If pData(COL.DR_AMT) <> "0" Then
         pData(COL.DR_AMT) = Format_Money(pData(COL.DR_AMT))
         pData(COL.CR_AMT) = ""
         pData(COL.JR_FLAG) = "D"
      Else
         pData(COL.JR_FLAG) = "C"
         pData(COL.DR_AMT) = ""
         pData(COL.CR_AMT) = Format_Money(pData(COL.CR_AMT))
      End If

      If oldType <> pData(COL.JR_FLAG) Then
         bNewGroup = True
      Else
         bNewGroup = False
      End If


      If OldJournalGroup <> pData(COL.JOURNAL_GROUP) Then
         countGroup = countGroup + 1
      Else
         pData(COL.JOURNAL_DATE) = ""
      End If

      pData(COL.JOURNAL_DETAIL) = Format_Cr_Dr(pData(COL.acc_name), pData(COL.JR_FLAG), bNewGroup)

      If OldJournalGroup <> pData(COL.JOURNAL_GROUP) And i > 0 Then

         ReDim pData2(COL.count) As String
         pData2(COL.JOURNAL_DETAIL) = mCArray(i - 1, COL.JOURNAL_DESCRIPTION)
         pData2(COL.JOURNAL_DESCRIPTION) = mCArray(i - 1, COL.JOURNAL_DESCRIPTION)
         pData2(COL.JOURNAL_GROUP) = Val(mCArray(i - 1, COL.JOURNAL_GROUP))
         mCArray.Add pData2
         OldJournalGroup = "1"
      End If

      oldType = pData(COL.JR_FLAG)
      OldJournalGroup = "1"
      mCArray.Add pData
   Next i
   ReDim pData2(COL.count) As String
   pData2(COL.JOURNAL_DETAIL) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION")
   pData2(COL.JOURNAL_DESCRIPTION) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION")
   pData2(COL.JOURNAL_GROUP) = "1"
   mCArray.Add pData2
   mCGridEx.Rebind

   
     bLoadCOmplete = True
   GetDataReciept = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataReciept")
   err.Raise gErrhandler.LastErrNo, "GetDataReciept", gErrhandler.LastErrMsg
End Function

Private Function GetDataSpecial(rcode As Long) As Boolean
On Error GoTo ErrHandle
   Dim RowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim bNewGroup As Boolean
   Dim oldType As String
   Dim OldJournalGroup As String
   RowCount = Val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.acc_code, "ACC_CODE")
   Call cls.SetValue(COL.ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.CR_AMT, "CR_AMT")
   Call cls.SetValue(COL.DR_AMT, "DR_AMT")
   Call cls.SetValue(COL.acc_name, "ACC_NAME")
  
   mCArray.Clear
   bNewGroup = True
   countGroup = 0
   For i = 0 To RowCount - 1
      ReDim pData(COL.count) As String
      ReDim Preserve mEfType(i + 1) As String
      
      mEfType(i + 1) = gSaSc.SASDGetValue(rcode, "EF_TYPE")
      pData(COL.ACC_ID) = cls.GetValue(COL.ACC_ID)
      pData(COL.acc_code) = cls.GetValue(COL.acc_code)
      pData(COL.acc_name) = cls.GetValue(COL.acc_name)
      pData(COL.CR_AMT) = cls.GetValue(COL.CR_AMT)
      pData(COL.DR_AMT) = cls.GetValue(COL.DR_AMT)
      pData(COL.JOURNAL_DESCRIPTION) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION")
      pData(COL.JOURNAL_DATE) = ThaiDate(gSaSc.SASDGetValue(rcode, "JOURNAL_DATE"))
      pData(COL.JOURNAL_GROUP) = "1"
            
      If pData(COL.DR_AMT) <> "0" Then
         pData(COL.DR_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "INV_AMT"))
         pData(COL.CR_AMT) = ""
         pData(COL.JR_FLAG) = "D"
      Else
         pData(COL.JR_FLAG) = "C"
         pData(COL.DR_AMT) = ""
         pData(COL.CR_AMT) = Format_Money(gSaSc.SASDGetValue(rcode, "INV_AMT"))
      End If
         
      If oldType <> pData(COL.JR_FLAG) Then
         bNewGroup = True
      Else
         bNewGroup = False
      End If
            
            
      If OldJournalGroup <> pData(COL.JOURNAL_GROUP) Then
         countGroup = countGroup + 1
      Else
         pData(COL.JOURNAL_DATE) = ""
      End If

      pData(COL.JOURNAL_DETAIL) = Format_Cr_Dr(pData(COL.acc_name), pData(COL.JR_FLAG), bNewGroup)
      
      If OldJournalGroup <> pData(COL.JOURNAL_GROUP) And i > 0 Then
         
         ReDim pData2(COL.count) As String
         pData2(COL.JOURNAL_DETAIL) = mCArray(i - 1, COL.JOURNAL_DESCRIPTION)
         pData2(COL.JOURNAL_DESCRIPTION) = mCArray(i - 1, COL.JOURNAL_DESCRIPTION)
         pData2(COL.JOURNAL_GROUP) = Val(mCArray(i - 1, COL.JOURNAL_GROUP))
         mCArray.Add pData2
         OldJournalGroup = "1"
      End If
      
      oldType = pData(COL.JR_FLAG)
      OldJournalGroup = "1"
      mCArray.Add pData
   Next i
   ReDim pData2(COL.count) As String
   pData2(COL.JOURNAL_DETAIL) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION")
   pData2(COL.JOURNAL_DESCRIPTION) = gSaSc.SASDGetValue(rcode, "JOURNAL_DESCRIPTION")
   pData2(COL.JOURNAL_GROUP) = "1"
   mCArray.Add pData2
   mCGridEx.Rebind

   bLoadCOmplete = True
   GetDataSpecial = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataSpecial")
   err.Raise gErrhandler.LastErrNo, "GetDataSpecial", gErrhandler.LastErrMsg
End Function

Private Function LoadData(Optional retCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim RowCount As Long
Dim pData() As String
Dim pData2() As String
Dim cls As clsPipeData
Dim oldType As String
Dim bNewGroup As Boolean
Dim OldJournalGroup As String
Dim serviceName As String
LoadData = False
bLoadCOmplete = False
   
   If bNormalJournal = Normal Then
      serviceName = "A5_LstPrepareJournal"
   ElseIf bNormalJournal = A2_LstDefaultJR Then
      serviceName = "A2_LstDefaultJR"
   ElseIf bNormalJournal = A2_LstReceiptJR Then
      serviceName = "A2_LstReceiptJR"
   ElseIf bNormalJournal = A2_LstSendJR Then
      serviceName = "A2_LstSendJR"
   ElseIf bNormalJournal = A2_LstCBRefundJR Then
      serviceName = "A2_LstCBRefundJR"
   ElseIf bNormalJournal = A2_LstEMPRefundJR Then
      serviceName = "A2_LstEMPRefundJR"
   ElseIf bNormalJournal = A2_LstReceiptRvJR Then
      serviceName = "A2_LstReceiptRvJR"
   ElseIf bNormalJournal = A1_LstAdjustBankBalanceJR Then
      serviceName = "A1_LstAdjustBankBalanceJR"
   ElseIf bNormalJournal = A2_LstWithdrawJr Then
      serviceName = "A2_LstWithdrawJr"
   End If
   
   If Not CallService(gSaSc, serviceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   
   If bNormalJournal = A2_LstDefaultJR Then
      LoadData = GetDataSend(rcode)
   ElseIf bNormalJournal = A1_LstAdjustBankBalanceJR Then
      LoadData = GetDataAdjustBankBalanceJR(rcode)
      GoTo BEFORE_EXIT
   ElseIf bNormalJournal = A2_LstSendJR Or bNormalJournal = A2_LstReceiptJR Or bNormalJournal = A2_LstWithdrawJr Or bNormalJournal = A2_LstReceiptRvJR Then
      LoadData = GetDataSend(rcode)
   ElseIf bNormalJournal = A2_LstCBRefundJR Or bNormalJournal = A2_LstEMPRefundJR Then
      LoadData = GetDataReciept(rcode)
      GoTo BEFORE_EXIT
   End If
   
   RowCount = Val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
  
   mCArray.Clear
   bNewGroup = True
   countGroup = 0

   For i = 0 To RowCount - 1
      ReDim pData(COL.count) As String
      Call cls.SetValue(i, "RECORD")
      
      pData(COL.ACC_ID) = cls.GetValue(i)
      pData(COL.acc_code) = cls.GetValue(i)
      pData(COL.acc_name) = cls.GetValue(i)
      pData(COL.status) = cls.GetValue(i)
      pData(COL.JR_FLAG) = cls.GetValue(i)
      pData(COL.JOURNAL_DESCRIPTION) = cls.GetValue(i)
      pData(COL.JOURNAL_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.JR_AMT) = cls.GetValue(i)
      pData(COL.JOURNAL_GROUP) = cls.GetValue(i)
      
      If bNormalJournal = A2_LstSendJR Then
      
      End If
      
            
      If pData(COL.JR_FLAG) = "D" Then
         pData(COL.DR_AMT) = Format_Money(pData(COL.JR_AMT))
      Else
         pData(COL.CR_AMT) = Format_Money(pData(COL.JR_AMT))
      End If
         
      If oldType <> pData(COL.JR_FLAG) Then
         bNewGroup = True
      Else
         bNewGroup = False
      End If
            
            
      If OldJournalGroup <> pData(COL.JOURNAL_GROUP) Then
         countGroup = countGroup + 1
      Else
         pData(COL.JOURNAL_DATE) = ""
      End If
            
      pData(COL.JOURNAL_DETAIL) = Format_Cr_Dr(pData(COL.acc_name), pData(COL.JR_FLAG), bNewGroup)
      
      If OldJournalGroup <> pData(COL.JOURNAL_GROUP) And i > 0 Then
         
         ReDim pData2(COL.count) As String
         pData2(COL.JOURNAL_DETAIL) = mCArray(i - 1, COL.JOURNAL_DESCRIPTION)
         pData2(COL.JOURNAL_DESCRIPTION) = mCArray(i - 1, COL.JOURNAL_DESCRIPTION)
         pData2(COL.JOURNAL_GROUP) = Val(mCArray(i - 1, COL.JOURNAL_GROUP))
         mCArray.Add pData2
         OldJournalGroup = pData(COL.JOURNAL_GROUP)
      End If
      
      oldType = pData(COL.JR_FLAG)
      OldJournalGroup = pData(COL.JOURNAL_GROUP)
      mCArray.Add pData
   Next i
   ReDim pData2(COL.count) As String
   pData2(COL.JOURNAL_DETAIL) = pData(COL.JOURNAL_DESCRIPTION)
   pData2(COL.JOURNAL_DESCRIPTION) = pData(COL.JOURNAL_DESCRIPTION)
   pData2(COL.JOURNAL_GROUP) = pData(COL.JOURNAL_GROUP)
   mCArray.Add pData2
   mCGridEx.Rebind
   LoadData = True
   bLoadCOmplete = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub UpdateJournalDescription()
On Error GoTo ErrHandle

   Dim Row As Long
   Dim i As Long
   Dim j As Long
   Dim bComplete As Boolean
   Dim LastRow As Long
   Dim jrGroup As String
   Row = grdData.Row
   jrGroup = mCArray(Row, COL.JOURNAL_GROUP)
   
   bComplete = False
   
   For i = 1 To mCArray.ItemCount
      
      If mCArray(i, COL.JOURNAL_GROUP) = jrGroup Then
         For j = i To mCArray.ItemCount
            If mCArray(j, COL.JOURNAL_GROUP) <> jrGroup Then
               LastRow = j
               GoTo COMPLETE
            End If
            
            mCArray(j, COL.JOURNAL_DESCRIPTION) = txtDescription.Text
            
         Next j
COMPLETE:
         mCArray(j - 1, COL.JOURNAL_DETAIL) = txtDescription.Text
         mCGridEx.Rebind
         bComplete = True
      End If
      If bComplete Then Exit For
   Next i
   
   grdData.Row = Row
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateJournalDescription")
   err.Raise gErrhandler.LastErrNo, "UpdateJournalDescription", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGrid()
On Error GoTo ErrHandle
   Dim Row As Long
   Row = grdData.Row
   
   If Row < 1 Then GoTo BEFORE_EXIT
   
   txtDescription.Text = mCArray(Row, COL.JOURNAL_DESCRIPTION)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   err.Raise gErrhandler.LastErrNo, "grdData_RowColChange", gErrhandler.LastErrMsg
End Sub
