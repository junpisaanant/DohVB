VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmJournalTracking 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "รายละเอียดการลงบัญชี [JournalTracking]"
   ClientHeight    =   7785
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12375
   FillColor       =   &H0080FFFF&
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7785
   ScaleWidth      =   12375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   555
      Left            =   1620
      TabIndex        =   4
      Top             =   6450
      Width           =   6615
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   180
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6180
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   7
         Top             =   150
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   3
      Top             =   6540
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   2
      Top             =   6540
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin GridEX20.GridEX grdData 
         Height          =   6000
         Left            =   120
         TabIndex        =   1
         Top             =   210
         Width           =   11445
         _ExtentX        =   20188
         _ExtentY        =   10583
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         RowHeight       =   19
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmJournalTracking.frx":0000
         FormatStyle(2)  =   "frmJournalTracking.frx":015C
         FormatStyle(3)  =   "frmJournalTracking.frx":020C
         FormatStyle(4)  =   "frmJournalTracking.frx":02C0
         FormatStyle(5)  =   "frmJournalTracking.frx":0398
         FormatStyle(6)  =   "frmJournalTracking.frx":0450
         FormatStyle(7)  =   "frmJournalTracking.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmJournalTracking.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8250
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmJournalTracking"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmJournalTracking"
Private Const SCREEN_ID = "JOURNAL_TRACKING"
Private Const TITLE_NAME = "รายละเอียดการลงบัญชี"
Private Const CREDIT = "C"
Private Const DEBIT = "D"

   
Private Enum COL
   C_JOURNAL_STEP = 0
   C_JOURNAL_DATE
   C_JOURNAL_NO
   C_JOURNAL_DESC
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_DOC_TYPE
   C_ACC_NAME
   C_TYPE
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private m_Cancel As Boolean
Private mOrgID As String
Private mOrgCenter As String
Private mDocID As String
Private mDocType As String
Private mServiceOption As String
Private mAppCode As String
Dim sOldType As String
Dim sOldDoc As String
Dim strTmpJourDesc As String
Dim strTmpJourNo As String
Dim bFirstDetail As Boolean
Dim fmtCon As JSFmtConditions
Dim mErrCode As Long
Dim rpt As clsReport

Public Property Let P_ORG_ID(sOrgId As String)
   mOrgID = sOrgId
End Property

Public Property Let P_ORG_CENTER(sOrgCenter As String)
   mOrgCenter = sOrgCenter
End Property

Public Property Let P_DOC_ID(sDocId As String)
   mDocID = sDocId
End Property

Public Property Let P_DOC_TYPE(sDocType As String)
   mDocType = sDocType
End Property

Public Property Let P_SERVICE_OPTION(sServiceOption As String)
   mServiceOption = sServiceOption
End Property

Public Property Let P_APP_CODE(sAppCode As String)
   mAppCode = sAppCode
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property


Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
Unload Me
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(txtToFile.Text) Then
         mLock.UnlockUI
         If txtToFile.Visible And txtToFile.Enabled Then
            txtToFile.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  save file ################

'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If

'############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ProcessReport() As Boolean
   On Error GoTo ErrHandle
   
   ProcessReport = False
   
         Set rpt = New clsJournalTracking
         Call rpt.AddParam(mOrgID, "ORG_ID")
         Call rpt.AddParam(mOrgCenter, "ORG_CENTER")
         Call rpt.AddParam(mDocID, "DOC_ID")
         Call rpt.AddParam(mDocType, "DOC_TYPE")
         Call rpt.AddParam(mServiceOption, "SERVICE_OPTION")
         Call rpt.AddParam(mAppCode, "APP_CODE")

ProcessReport = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdToFile_Click()
   On Error GoTo ErrHandle

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Call InitForm_Style(Me, True, True)
   Call InitialGrid
   Call SetTabIndex
   Call CenterForm(Me)
   Call LoadData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, False, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ลงบัญชี", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงการลงบัญชี", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 25, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOC_TYPE,", 0, jgexAlignRight, , , False)
   

   m_TotalWidth = 95

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   If mServiceOption = "A" Then
        Set fmtCon = grdData.FmtConditions
        With fmtCon
           With .Add(COL.C_DOC_TYPE + 1, jgexEqual, mDocType).FormatStyle
              .BackColor = &HC0FFFF
           End With
        End With
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   cmdPrint.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtToFile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
    Index = Index + 1
   cmdExit.TabIndex = Index
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(COL.C_COUNT) As String
   Dim oldJournalNo As String
   Dim newJournalNo As String
   Dim newJournalDesc As String
   Dim oldJournalDesc As String
   Dim newJournalStep As String
   Dim oldJournalStep As String
   Dim newJournalDate As String
   Dim oldJournalDate As String
   Dim accName As String
   Dim refDocType As String
   Dim oldRefDocType As String
   LoadData = False
   
   mCArray.Clear
   
  
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", mOrgCenter) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_ID", mDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", mDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
 
  
   If mAppCode = "A1" Then
       If Not modUtil.CallService(gSaSc, "A1_SrhJournalTracking", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   ElseIf mAppCode = "A2" Then
       If Not modUtil.CallService(gSaSc, "A2_SrhJournalTracking", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
    ElseIf mAppCode = "A3" Then
       If Not modUtil.CallService(gSaSc, "A3_SrhJournalTracking", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_JOURNAL_STEP, "JOURNAL_STEP")
   Call cls.SetValue(COL.C_JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(COL.C_JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(COL.C_JOURNAL_DESC, "JOURNAL_DESC")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_DR_AMT, "DR_AMT")
   Call cls.SetValue(COL.C_CR_AMT, "CR_AMT")
   Call cls.SetValue(COL.C_TYPE, "JR_FLAG")
   Call cls.SetValue(COL.C_DOC_TYPE, "REF_DOC_TYPE")



   For i = 0 To RowCount - 1
      newJournalNo = cls.GetValue(COL.C_JOURNAL_NO)
      newJournalDesc = cls.GetValue(COL.C_JOURNAL_DESC)
      newJournalStep = cls.GetValue(COL.C_JOURNAL_STEP)
      newJournalDate = ThaiDate(cls.GetValue(COL.C_JOURNAL_DATE))
      refDocType = cls.GetValue(COL.C_DOC_TYPE)
      accName = cls.GetValue(COL.C_ACC_NAME)
      If i = 0 Then
         oldJournalNo = newJournalNo
         oldJournalDesc = newJournalDesc
      End If
      
      If newJournalNo <> oldJournalNo Then
            pData(COL.C_JOURNAL_STEP) = ""
            pData(COL.C_JOURNAL_DATE) = ""
            pData(COL.C_JOURNAL_NO) = ""
            pData(COL.C_JOURNAL_DESC) = oldJournalDesc
            pData(COL.C_ACC_CODE) = ""
            pData(COL.C_DOC_TYPE) = IIf(oldRefDocType = mDocType, mDocType, "")
            pData(COL.C_DR_AMT) = ""
            pData(COL.C_CR_AMT) = ""
            pData(COL.C_TYPE) = ""
            
            mCArray.Add pData
      End If
      
         If (newJournalNo <> oldJournalNo) Or i = 0 Then
         pData(COL.C_JOURNAL_STEP) = newJournalStep
         pData(COL.C_JOURNAL_DATE) = newJournalDate
         pData(COL.C_JOURNAL_NO) = newJournalNo
         Else
          pData(COL.C_JOURNAL_STEP) = ""
          pData(COL.C_JOURNAL_DATE) = ""
          pData(COL.C_JOURNAL_NO) = ""
         End If

         pData(COL.C_JOURNAL_DESC) = accName
         pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
         pData(COL.C_ACC_NAME) = accName
         pData(COL.C_DR_AMT) = Format_Money(cls.GetValue(COL.C_DR_AMT))
         pData(COL.C_CR_AMT) = Format_Money(cls.GetValue(COL.C_CR_AMT))
         pData(COL.C_TYPE) = cls.GetValue(COL.C_TYPE)
         pData(COL.C_DOC_TYPE) = refDocType
      
      Select Case pData(COL.C_TYPE)
         Case "D"
            pData(COL.C_TYPE) = DEBIT
         Case "C"
            pData(COL.C_TYPE) = CREDIT
      End Select
      
      If sOldType <> pData(COL.C_TYPE) Or sOldType = "" Then
         bFirstDetail = True
         sOldType = pData(COL.C_TYPE)
      Else
         bFirstDetail = False
      End If
      
      strTmpJourDesc = pData(COL.C_JOURNAL_DESC)
      pData(COL.C_JOURNAL_DESC) = Format_Cr_Dr(pData(COL.C_ACC_NAME), pData(COL.C_TYPE), bFirstDetail)
           
      mCArray.Add pData
                     
      oldJournalNo = newJournalNo
      oldJournalDesc = newJournalDesc
      oldJournalStep = newJournalStep
      oldJournalDate = newJournalDate
      oldRefDocType = refDocType
      
   Next i
   
      pData(COL.C_JOURNAL_STEP) = ""
      pData(COL.C_JOURNAL_DATE) = ""
      pData(COL.C_JOURNAL_NO) = ""
      pData(COL.C_JOURNAL_DESC) = oldJournalDesc
      pData(COL.C_ACC_CODE) = ""
      pData(COL.C_ACC_NAME) = ""
      pData(COL.C_DOC_TYPE) = IIf(oldRefDocType = mDocType, mDocType, "")
      pData(COL.C_DR_AMT) = ""
      pData(COL.C_CR_AMT) = ""
      pData(COL.C_TYPE) = ""
      mCArray.Add pData
   
   
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


