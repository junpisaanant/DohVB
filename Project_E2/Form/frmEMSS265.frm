VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS265 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แก้ไขมิเตอร์เลิกงานประจำวัน"
   ClientHeight    =   5085
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9990
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5085
   ScaleWidth      =   9990
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5070
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9975
      Begin EMS.SmartTextBox txtDOHName 
         Height          =   315
         Left            =   4755
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   330
         Width           =   3030
         _ExtentX        =   5345
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   7335
         TabIndex        =   5
         Top             =   4590
         Width           =   1215
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   180
         TabIndex        =   1
         Top             =   4590
         Width           =   1215
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3450
         Left            =   195
         TabIndex        =   3
         Top             =   1080
         Width           =   9600
         _ExtentX        =   16933
         _ExtentY        =   6085
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS265.frx":0000
         FormatStyle(2)  =   "frmEMSS265.frx":015C
         FormatStyle(3)  =   "frmEMSS265.frx":020C
         FormatStyle(4)  =   "frmEMSS265.frx":02C0
         FormatStyle(5)  =   "frmEMSS265.frx":0398
         FormatStyle(6)  =   "frmEMSS265.frx":0450
         FormatStyle(7)  =   "frmEMSS265.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS265.frx":0550
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1980
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   675
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtDohNo 
         Height          =   315
         Left            =   1980
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   330
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtMonth 
         Height          =   315
         Left            =   4755
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   675
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   8595
         TabIndex        =   4
         Top             =   4590
         Width           =   1215
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8595
         TabIndex        =   2
         Top             =   4590
         Width           =   1215
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1815
         TabIndex        =   10
         Top             =   720
         Width           =   105
      End
      Begin VB.Label lblMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4305
         TabIndex        =   9
         Top             =   720
         Width           =   390
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อเครื่องจักรกล"
         Height          =   195
         Left            =   3585
         TabIndex        =   8
         Top             =   360
         Width           =   1110
      End
      Begin VB.Label lblCode 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   195
         Left            =   360
         TabIndex        =   7
         Top             =   360
         Width           =   1560
      End
   End
End
Attribute VB_Name = "frmEMSS265"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS265"
Private Const SCREEN_ID As String = "EMSS265"
Private Const TITLE_NAME As String = "แก้ไขมิเตอร์เลิกงานประจำวัน"
Private tmpArray As CgrdArray
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mCancel As Boolean
Private mYear As String
Private mMonthName As String
Private mMonth As String
Private mDohNo As String
Private mDohName As String
Private mDohId As String
Private Enum COL
   SEQ = 0
   DOC_DATE
   ORG_NAME
   Meter
   METER_STATUS
   UPD_METER
   CHK
   DOH_ID
   OWN_ORG_ID
   EDIT_FLAG
   TRANS_TO_ORG_ID
   count
End Enum

Private m_OPTION_STATUS As Boolean
Public Property Let DOHID(val As String)
    mDohId = val
End Property
Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property
Public Property Let YEAR(val As String)
   mYear = val
End Property
Public Property Let MONTHNAME(val As String)
   mMonthName = val
End Property
Public Property Let month(val As String)
   mMonth = val
End Property
Public Property Let DOHNO(val As String)
   mDohNo = val
End Property
Public Property Let DOHNAME(val As String)
   mDohName = val
End Property
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle
   
   mCancel = True
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub LoadData()
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim orgName As String
   Dim orgCode As String
   Dim rowCount As Long
   Dim cls As clsPipeData
   Dim pData(COL.count) As String
   Dim month As String
   
   cmdEdit.Visible = False
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MONTH", mMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mDohId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
   


   If Not CallService(gSASc, "E2_LstEc1Meter", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSASc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, RowPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   For i = 0 To rowCount - 1
      Call cls.SetValue(i, "RECORD")
      pData(COL.SEQ) = i + 1
      pData(COL.DOC_DATE) = ThaiDate(cls.GetValue(i))
      
      pData(COL.METER_STATUS) = cls.GetValue(i)
      pData(COL.OWN_ORG_ID) = cls.GetValue(i)
      orgName = cls.GetValue(i)
      orgCode = cls.GetValue(i)
      pData(COL.ORG_NAME) = orgCode & " " & orgName
      pData(COL.Meter) = cls.GetValue(i)
      pData(COL.TRANS_TO_ORG_ID) = cls.GetValue(i)
      
      pData(COL.UPD_METER) = pData(COL.Meter)
      pData(COL.DOH_ID) = mDohId
      
      If (pData(COL.TRANS_TO_ORG_ID) = gUser.ORG_ID Or pData(COL.OWN_ORG_ID) = gUser.ORG_ID) Then
         pData(COL.EDIT_FLAG) = "Y"
      Else
         pData(COL.EDIT_FLAG) = "N"
      End If
         
         
         
      Call mCArray.Add(pData)
   Next i
   
   mCGridEX.Rebind
   cmdEdit.Visible = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วัน/เดือน/ปี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อยู่ที่", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์เลิกงาน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditDropDown, "สภาพมิเตอร์", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "แก้ไขมิเตอร์เลิกงานเป็น", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ทดมิเตอร์", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EDIT_FLAG", 4, jgexAlignRight, , , False)
   
   
   m_TotalWidth = 24
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   grdData.Columns(COL.METER_STATUS + 1).HasValueList = True
   grdData.Columns(COL.METER_STATUS + 1).ValueList.Add METER_STATUS_NOT_USE, METER_STATUS_NOT_USE_DESC
   grdData.Columns(COL.METER_STATUS + 1).ValueList.Add METER_STATUS_USE, METER_STATUS_USE_DESC
   
   Call mCArray.init(COL.count)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)



   Set fmtCon = grdData.FmtConditions.Add(COL.EDIT_FLAG + 1, jgexEqual, "N")
   fmtCon.FormatStyle.BackColor = COLOR_DISABLED_TEXT


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call LoadData
   Call SetButton(Enum_ScrMode.Ready)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub SetButton(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case mode
      Case Ready:
         cmdEdit.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         grdData.AllowEdit = False
         mCGridEX.AllowColEdit(COL.METER_STATUS + 1) = False
         mCGridEX.AllowColEdit(COL.UPD_METER + 1) = False
         mCGridEX.AllowColEdit(COL.CHK + 1) = False
         mCGridEX.Prompt_Clear
         mCGridEX.Rebind
      Case edit:
         cmdEdit.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         grdData.AllowEdit = True
         mCGridEX.AllowColEdit(COL.METER_STATUS + 1) = True
         mCGridEX.AllowColEdit(COL.UPD_METER + 1) = True
         mCGridEX.AllowColEdit(COL.CHK + 1) = True
         mCGridEX.Prompt_Clear
         mCGridEX.Prompt_Add (COL.METER_STATUS + 1)
         mCGridEX.Prompt_Add (COL.UPD_METER + 1)
         mCGridEX.Prompt_Add (COL.CHK + 1)
         mCGridEX.Rebind
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Long
   
   row = grdData.row
   Call SetButton(Enum_ScrMode.edit)
   grdData.row = row
   grdData.COL = COL.UPD_METER + 1
   
   mLock.UnlockUI
   grdData.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
   If Not ValidateMeter Then GoTo BEFORE_EXIT
   If Not UpdateMeter Then GoTo BEFORE_EXIT
   mCancel = False
   Me.Hide
   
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
Private Function ValidateMeter() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim tmp As Long
  ValidateMeter = False
   tmp = grdData.row
   
   For i = 1 To mCArray.ItemCount
      If val(mCArray(i, COL.UPD_METER)) < 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "มิเตอร์เลิกงาน ", " ต้องมีค่ามากกว่า 0"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         grdData.row = i
         grdData.COL = COL.UPD_METER + 1
         grdData.SetFocus
         GoTo BEFORE_EXIT
      End If
   Next i
   ValidateMeter = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMeter")
   Err.Raise gErrhandler.LastErrNo, "ValidateMeter", gErrhandler.LastErrMsg
End Function
Private Function UpdateMeter() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim row As Long
Dim retCOde As Long
UpdateMeter = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   

   For i = 0 To mCArray.ItemCount - 1
      row = i + 1
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", mCArray(row, COL.DOH_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mCArray(row, COL.DOC_DATE)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "ORG_ID", gUser.ORG_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "NEW_METER_END_OF_DAY", mCArray(row, COL.UPD_METER), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "METER_STATUS", mCArray(row, COL.METER_STATUS), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH", mMonth, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "USER_NAME", gUserName, i) Then GoTo BEFORE_EXIT
   Next i


   If Not SASDAddVar(gSASc, pSASD, "RECORD_COUNT", i) Then GoTo BEFORE_EXIT
    


   If Not CallService(gSASc, "E2_UpdEC1Meter", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT



   
   If Not SASDShow_Return_Update(gSASc, rcode, retCOde) Then
      If retCOde = RET_INVALID_PRECONDITION Then
         If gSASc.SASDGetValue(rcode, "ROW_INDEX") = "" Then GoTo BEFORE_EXIT
         row = val(gSASc.SASDGetValue(rcode, "ROW_INDEX"))
         grdData.row = row + 1
         grdData.COL = COL.UPD_METER + 1
         grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

UpdateMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateMeter")
   Err.Raise gErrhandler.LastErrNo, "UpdateMeter", gErrhandler.LastErrMsg
End Function


'===============================================================================

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   txtDohNo.Text = mDohNo
   txtDOHName.Text = mDohName
   txtYear.Text = mYear
   txtMonth.Text = mMonthName
   
   Call LoadData
   bFromLoad = True

   mCancel = True
   cmdSave.Visible = False
   cmdCancel.Visible = False
   
   Call SetButton(Enum_ScrMode.Ready)
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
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



'===============================================================================

'=================================== Button ===================================


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub grdData_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
   If grdData.value(COL.OWN_ORG_ID + 1) <> gUser.ORG_ID Then Cancel = True
   If grdData.value(COL.METER_STATUS + 1) = METER_STATUS_NOT_USE Then Cancel = True
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS265_1
   Set frm = New frmEMSS265_1
   
   If grdData.COL <> COL.CHK + 1 Then GoTo BEFORE_EXIT
   
   frm.START_DATE = grdData.value(COL.DOC_DATE + 1)
   Load frm
   frm.show vbModal
   
   grdData.value(COL.CHK + 1) = "0"
   Call mCGridEX.RefreshRowIndex(grdData.row)
      
   If frm.END_DATE = gConstMskDate Then GoTo BEFORE_EXIT

   Call AutoUpdMeter(frm.END_DATE)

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
Private Sub AutoUpdMeter(endDate As String)
On Error GoTo ErrHandle
   Dim lDate As Long
   Dim i As Long
   Dim lRound As Long
   Dim addValue As Long
   Dim tmpRow As Long
   Dim result As Long
   tmpRow = grdData.row
   lDate = DateDiff("d", grdData.value(COL.DOC_DATE + 1), endDate)
   addValue = grdData.value(COL.UPD_METER + 1) - mCArray(grdData.row, COL.Meter)
   lRound = 1
   mCArray(tmpRow, COL.CHK) = ""
   For i = grdData.row To grdData.row + lDate
      If i > mCArray.ItemCount Then Exit For
      If DateCompare(mCArray(i, COL.DOC_DATE), endDate) < 0 Then GoTo NEXT_LOOP
      If mCArray(i, COL.METER_STATUS) = METER_STATUS_NOT_USE Then
       Call MsgBox("ไม่สามารถแก้ไขมิเตอร์ ณ วันที่ " & mCArray(i, COL.DOC_DATE) & " ได้เนื่องจากมิเตอร์มีสถานะ ชำรุด/ไม่มีมิเตอร์ ", vbExclamation, MSG_TITLE_EXCLAMATION)
       mCGridEX.Rebind
       grdData.row = i
       GoTo BEFORE_EXIT
      End If
      If mCArray(i, COL.UPD_METER) = 0 Then
         mCArray(i, COL.UPD_METER) = mCArray(i - 1, COL.UPD_METER) + addValue
      Else
         mCArray(i, COL.UPD_METER) = mCArray(i, COL.Meter) + addValue
      End If
      lRound = lRound + 1
NEXT_LOOP:
   Next i
   
   mCGridEX.Rebind
   grdData.row = tmpRow
   grdData.COL = COL.UPD_METER + 1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AutoUpdMeter")
   Err.Raise gErrhandler.LastErrNo, "AutoUpdMeter", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    
   If grdData.COL <> COL.UPD_METER + 1 Then GoTo BEFORE_EXIT
    
   If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> 8 Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
   If Len(Replace(grdData.value(COL.UPD_METER + 1), "-", "")) >= 9 And KeyAscii <> 8 Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
      

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
