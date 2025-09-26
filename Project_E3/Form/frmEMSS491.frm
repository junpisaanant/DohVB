VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS491 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS491.frx":0000
   ClientHeight    =   6825
   ClientLeft      =   1605
   ClientTop       =   2145
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4845
      Left            =   120
      TabIndex        =   15
      Top             =   60
      Width           =   11415
      Begin VB.CommandButton cmdSelect 
         Caption         =   "แสดงข้อมูล"
         Height          =   360
         Left            =   5910
         TabIndex        =   1
         Top             =   210
         Width           =   1215
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   4680
         TabIndex        =   0
         Top             =   240
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin GridEX20.GridEX grdEX 
         Height          =   4065
         Left            =   180
         TabIndex        =   2
         Top             =   690
         Width           =   11025
         _ExtentX        =   19447
         _ExtentY        =   7170
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   5
         Column(1)       =   "frmEMSS491.frx":0005
         Column(2)       =   "frmEMSS491.frx":0139
         Column(3)       =   "frmEMSS491.frx":0231
         Column(4)       =   "frmEMSS491.frx":0331
         Column(5)       =   "frmEMSS491.frx":0431
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS491.frx":0535
         FormatStyle(2)  =   "frmEMSS491.frx":0691
         FormatStyle(3)  =   "frmEMSS491.frx":0741
         FormatStyle(4)  =   "frmEMSS491.frx":07F5
         FormatStyle(5)  =   "frmEMSS491.frx":08CD
         FormatStyle(6)  =   "frmEMSS491.frx":0985
         ImageCount      =   0
         PrinterProperties=   "frmEMSS491.frx":0A65
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปี พ.ศ."
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3480
         TabIndex        =   16
         Top             =   270
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   1425
      Left            =   120
      TabIndex        =   11
      Top             =   4980
      Width           =   11415
      Begin VB.CheckBox CheckEdit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ไม่สามารถแก้ไขเอกสารได้"
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   5490
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   180
         Value           =   1  'Checked
         Width           =   2295
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   2760
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   180
         Width           =   2535
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   495
         Left            =   2760
         TabIndex        =   4
         Top             =   570
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         MultiLine       =   -1  'True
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
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้แก่เอกสาร: พ.6-01, พ.4-05, EA2, พ.6-08, พ.6-04, พ.6-05, พ.6-06, พ.1-03, พ.1-04"
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   1140
         Width           =   6375
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   315
         Left            =   1860
         TabIndex        =   13
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1860
         TabIndex        =   12
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   360
      Left            =   10440
      TabIndex        =   9
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   360
      Left            =   9300
      TabIndex        =   8
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   360
      Left            =   2400
      TabIndex        =   7
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   360
      Left            =   1260
      TabIndex        =   6
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   360
      Left            =   120
      TabIndex        =   5
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   360
      Left            =   10440
      TabIndex        =   10
      Top             =   6450
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS491"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS491"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "กำหนดเกี่ยวกับการแก้ไขเอกสาร"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_MAX_SHOW_UNCLOSE = 15
Private Const CONST_COL_COUNT = 7
Private Const CONST_MONTH = 0 '[n]  01, 02
Private Const CONST_STATUS_LOCK = 1 '[n] Y แก้ไขไม่ได้ N แก้ไขได้
Private Const CONST_REMARK = 2  '[n]   หมายเหตุ
Private Const CONST_CREATE_USER = 3 '[n] ชื่อผู้สร้าง
Private Const CONST_CREATE_DATETIME = 4 '[n]   วันที่สร้าง
Private Const CONST_UPDATE_USER = 5 '[n] ผู้ปรับปรุง
Private Const CONST_UPDATE_DATETIME = 6 '[n]   วันที่ปรับปรุง

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private Enum sTypeCommand
   command_Select = 1  'แสดงข้อมูล
   command_Clear = 2   'เปลี่ยนเงื่อนไข
End Enum

Private mScreenMode As TypeMode

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim Errcode As Long
Dim iRow As Long, iMonth As Long
Dim sYearMonth As String, sMonththai As String

iMonth = cboMonth.listindex + 1
If iMonth > 0 And iMonth < 13 Then
   sMonththai = LongMonthTH(iMonth)
End If

If grdEX.row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.row
      If MsgBox(GetMsg(Delete_Data_Confirm, "กำหนดเกี่ยวกับการ" & vbNewLine & "แก้ไขเอกสารเดือน " & sMonththai), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         If Not Delete_ToDB(sMonththai) Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.row)
         mCGridEx.Rebind
         
         If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.name): GoTo BEFORE_EXIT
      '      If Errcode = RET_DATA_NOT_FOUND Or Errcode = ERR_CODE_NO_DATA Then
      '         Call GetResMsg(0, "เงื่อนไขที่เลือก ยังไม่เคยบันทึกราคาประมาณการเครื่องจักรกล " & vbNewLine & "กรุณาเพิ่มรายการเครื่องจักรกล", , vbInformation, MSG_TITLE_INFORMATION)
      '      End If
         Call Enbled_Command(Errcode)
         Call LockScreenDisPlay(True)
         Call Change_CmdSelect(command_Clear)
         Call FillData
         mLock.UnlockUI
         If grdEX.ItemCount > 0 Then
            grdEX.row = iRow
            If grdEX.enabled Then grdEX.SetFocus
         Else
            If cmdAdd.enabled Then cmdAdd.SetFocus
         End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Delete_ToDB(ByVal sMonththai As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sYEAR_MONTH As String
Dim sData As String
Dim sMsg As String, mServiceName As String
Delete_ToDB = False

sMsg = "ไม่สามารถลบข้อมูลกำหนดเกี่ยวกับการ" & vbNewLine & "แก้ไขเอกสารเดือน " & sMonththai & " ได้"

sYEAR_MONTH = Trim$(txtYear.Text) & Format$(CStr(cboMonth.listindex + 1), "00")

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH", sYEAR_MONTH) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

mServiceName = "E3_DelEditDoc"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function


Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long

If cmdSelect.tag = command_Select Then  ' แสดงข้อมูล

   If Not Validate_Before_Search Then GoTo BEFORE_EXIT
   If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.name): GoTo BEFORE_EXIT
   If Errcode = RET_DATA_NOT_FOUND Or Errcode = ERR_CODE_NO_DATA Then
      Call GetResMsg(0, "เงื่อนไขที่เลือก ยังไม่เคยกำหนดเกี่ยวกับการแก้ไขเอกสาร " & vbNewLine & "กรุณาเพิ่มรายการ", , vbInformation, MSG_TITLE_INFORMATION)
   End If
   mScreenMode.Mode = Ready
   Call bSetUI(mScreenMode.Mode)
   Call Enbled_Command(Errcode)
   Call LockScreenDisPlay(True)
   Call Change_CmdSelect(command_Clear)
   Call FillData
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.enabled Then grdEX.SetFocus
   Else
      If cmdAdd.enabled Then cmdAdd.SetFocus
   End If
   
Else  ' Clear ข้อมูล

   mCArray.Clear
   mCGridEx.Rebind
   txtYear.Text = ""
   Call LockScreenDisPlay(False)
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call Change_CmdSelect(command_Select)
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus

End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim mServiceName As String
Dim blnEOF As Boolean
Dim in_YEAR As String, in_ORG_ID As String

LoadData = False
mCArray.Clear

in_YEAR = Trim$(txtYear.Text)
in_ORG_ID = gUser.ORG_ID

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "YEAR", in_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT

mServiceName = "E3_SrhEditDoc"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Errcode = RET_DATA_NOT_FOUND
   mCGridEx.Rebind
   LoadData = True
   'Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
ReDim pDataReturn(lngColCount - 1) As String
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To lngRowCount - 1

   Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
   
   If val(pDataReturn(0)) > 0 And val(pDataReturn(0)) < 13 Then
      pData(CONST_MONTH) = LongMonthTH(val(pDataReturn(0)))
   Else
      pData(CONST_MONTH) = ""
   End If
   
   pData(CONST_REMARK) = Trim$(pDataReturn(1))
   
   If Trim$(pDataReturn(2)) = FLAG_Y Then
      pData(CONST_STATUS_LOCK) = gConstNotEDIT_DOC
   ElseIf Trim$(pDataReturn(2)) = FLAG_N Then
      pData(CONST_STATUS_LOCK) = gConstEDIT_DOC
   Else
      pData(CONST_STATUS_LOCK) = ""
   End If
   
   pData(CONST_CREATE_USER) = pDataReturn(3)
   pData(CONST_CREATE_DATETIME) = ThaiDate(pDataReturn(4))
   pData(CONST_UPDATE_USER) = pDataReturn(5)
   pData(CONST_UPDATE_DATETIME) = ThaiDate(pDataReturn(6))
   
   mCArray.Add pData

Next

mCGridEx.Rebind
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function Validate_Before_Search() As Boolean
On Error GoTo ErrHandle

Validate_Before_Search = False

If Not Validate_Year(txtYear, True, "ประจำปีพ.ศ.") Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

Validate_Before_Search = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Before_Search")
   err.Raise gErrhandler.LastErrNo, "Validate_Before_Search", gErrhandler.LastErrMsg
End Function

Private Sub Enbled_Command(ByVal Errcode As Long)
On Error GoTo ErrHandle

If Errcode = RET_DATA_NOT_FOUND Or Errcode = ERR_CODE_NO_DATA Then
   cmdAdd.Visible = True
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Visible = False
   cmdEdit.enabled = False
   cmdDelete.Visible = False
   cmdDelete.enabled = False
   
Else
   cmdAdd.Visible = True
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Visible = True
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.Visible = True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Enbled_Command")
   err.Raise gErrhandler.LastErrNo, "Enbled_Command", gErrhandler.LastErrMsg
End Sub

Private Sub LockScreenDisPlay(ByVal blnLock As Boolean)
On Error GoTo ErrHandle

txtYear.enabled = Not blnLock
txtYear.TabStop = Not blnLock

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
   err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Sub Change_CmdSelect(ByVal sType As sTypeCommand)
On Error GoTo ErrHandle

cmdSelect.tag = sType
If sType = command_Select Then
   cmdSelect.Caption = "แสดงข้อมูล"
Else
   cmdSelect.Caption = "เปลี่ยนเงื่อนไข"
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_CmdSelect")
   err.Raise gErrhandler.LastErrNo, "Change_CmdSelect", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
      
         cmdAdd.enabled = False
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         cmdEdit.enabled = False
         cmdDelete.enabled = False
         cmdSelect.enabled = cBoolTag(cmdSelect.tag)
         grdEX.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtYear.name Then
                  UI.Locked = False
                  UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = False
               UI.TabStop = False
               UI.value = 0
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
               UI.TabStop = False
               UI.listindex = -1
            End If
         Next
         
      Case Enum_ScrMode.Ready
     
         cmdAdd.enabled = False
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)
         cmdAdd.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         cmdEdit.enabled = False
         cmdDelete.enabled = False
         cmdSelect.enabled = cBoolTag(cmdSelect.tag)
         grdEX.enabled = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtYear.name Then
                  UI.Locked = True
                  UI.TabStop = False
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = False
               UI.TabStop = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
               UI.TabStop = False
            End If
         Next
         
         
      Case Enum_ScrMode.Add
      
         cmdAdd.enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         cmdSelect.enabled = False
         grdEX.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtYear.name Then
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = True
               UI.TabStop = True
               UI.value = 0
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
               UI.TabStop = True
               UI.listindex = -1
            End If
         Next
         
         
      Case Enum_ScrMode.Edit
      
         cmdAdd.Visible = False
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdSelect.enabled = False
         cmdExit.Visible = False
         grdEX.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtYear.name Then
                  UI.Locked = False
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = True
                  UI.TabStop = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
               UI.TabStop = False
            End If
         Next
         
   End Select
   
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   CheckEdit.value = CHK_FALSE
   mLock.UnlockUI
   If cboMonth.enabled Then cboMonth.SetFocus
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim Errcode As Long
   
   
   mScreenMode.Mode = Ready
   Call bSetUI(mScreenMode.Mode)
   
   If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.name): GoTo BEFORE_EXIT
'      If Errcode = RET_DATA_NOT_FOUND Or Errcode = ERR_CODE_NO_DATA Then
'         Call GetResMsg(0, "เงื่อนไขที่เลือก ยังไม่เคยบันทึกราคาประมาณการเครื่องจักรกล " & vbNewLine & "กรุณาเพิ่มรายการเครื่องจักรกล", , vbInformation, MSG_TITLE_INFORMATION)
'      End If
   Call Enbled_Command(Errcode)
   Call LockScreenDisPlay(True)
   Call Change_CmdSelect(command_Clear)
   Call FillData
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.enabled Then grdEX.SetFocus
   Else
      If cmdAdd.enabled Then cmdAdd.SetFocus
   End If
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Edit
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   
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

Private Function Insert_ToDB(ByRef pComfirm As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sSTATUS_LOCK As String, sREMARK As String
Dim sYEAR_MONTH As String
Dim sData As String
Dim sDataThai As String
Dim mServiceName As String
'Dim strComfirm As String

Insert_ToDB = False

sYEAR_MONTH = Trim$(txtYear.Text) & Format$(CStr(cboMonth.listindex + 1), "00")
If CheckEdit.value = CHK_TRUE Then sSTATUS_LOCK = FLAG_Y Else sSTATUS_LOCK = FLAG_N
sREMARK = Trim$(txtRemark.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH", sYEAR_MONTH) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "STATUS_LOCK", sSTATUS_LOCK) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_CONFIRM", pComfirm) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT

mServiceName = "E3_InsEditDoc"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_ADD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Call ShowUnClose(rcode, pComfirm)

Insert_ToDB = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub ShowUnClose(ByVal plngSout As Long, ByRef pConfirm As String)
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngRecordCount As Long
   Dim strUnClose As String
   Dim strDocCode As String
   Dim strDocName As String
   Dim strDocDate As String
   Dim strDocNo As String
   Dim strCaptionNo As String
   
   lngRecordCount = val(gSASc.SASDGetValue(plngSout, "RECORD_COUNT"))
   If lngRecordCount <= 0 Then
      GoTo BEFORE_EXIT
   End If

   For i = 1 To lngRecordCount
      If i > CONST_MAX_SHOW_UNCLOSE Then
         strUnClose = strUnClose & "..." & vbCrLf
         Exit For
      End If
      lngRow = i - 1
         
      strDocCode = SASDGetValue_Array(gSASc, plngSout, "DOC_CODE", lngRow)
      strDocName = GetDocName(strDocCode)
      strDocDate = UserDateToThai(SASDGetValue_Array(gSASc, plngSout, "DOC_DATE", lngRow), True)
      strDocNo = SASDGetValue_Array(gSASc, plngSout, "DOC_NO", lngRow)
      If strDocCode = CONST_EMSF307_FLAG Then
         strCaptionNo = "  หมายเลขเครื่องจักรกล "
         If Len(strDocNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
            gCurrBudgetType = gBudgetEquipType.Gov_Code
         Else
            gCurrBudgetType = gBudgetEquipType.NonGov_Code
         End If
         strDocNo = Format_Machine(strDocNo, True)
      Else
         strCaptionNo = "  เลขที่ "
      End If
      strUnClose = strUnClose & strDocName & strCaptionNo & strDocNo & vbCrLf
   Next i
   frmMsgBox.NotWordWrap = True
   If MsgBox("พบเอกสารที่ยังไม่ได้ปิด" & _
                  vbCrLf & vbCrLf & _
                  strUnClose & _
                  vbCrLf & _
                  "ยืนยันการกำหนดให้ไม่สามารถแก้ไขเอกสาร", _
                  vbQuestion + vbDefaultButton2 + vbYesNo, MSG_TITLE_QUESTION) = vbYes Then
      pConfirm = "Y"
   Else
      pConfirm = "N"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowUnClose")
   err.Raise gErrhandler.LastErrNo, "ShowUnClose", gErrhandler.LastErrMsg
End Sub

Private Function Update_ToDB(ByRef pComfirm As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sSTATUS_LOCK As String, sREMARK As String
Dim sYEAR_MONTH As String
Dim sData As String
Dim sDataThai As String
Dim mServiceName As String
Update_ToDB = False

sYEAR_MONTH = Trim$(txtYear.Text) & Format$(CStr(cboMonth.listindex + 1), "00")
If CheckEdit.value = CHK_TRUE Then sSTATUS_LOCK = FLAG_Y Else sSTATUS_LOCK = FLAG_N
sREMARK = Trim$(txtRemark.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH", sYEAR_MONTH) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "STATUS_LOCK", sSTATUS_LOCK) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_CONFIRM", pComfirm) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT

mServiceName = "E3_UpdEditDoc"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Call ShowUnClose(rcode, pComfirm)

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim lngResult As Long
ValidateData = False

If cboMonth.listindex = -1 Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ประจำเดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboMonth.enabled Then cboMonth.SetFocus
   GoTo BEFORE_EXIT
Else
   lngResult = mCArray.FindItem(CONST_MONTH, Trim$(cboMonth.Text))
      If lngResult > 0 Then
         If mScreenMode.Mode = Edit Then
            If lngResult = grdEX.row Then
               GoTo STEP1
            End If
         End If
         Call GetResMsg(0, GetMsg(Duplicate_Data, "ประจำเดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboMonth.enabled Then cboMonth.SetFocus
         GoTo BEFORE_EXIT
      End If
End If

STEP1:

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 Dim blnAdd As Boolean
 Dim sCode As String
 Dim Errcode As Long
 Dim strConfirm As String
   
   If mScreenMode.Mode = Add Then
      blnAdd = True
      sCode = Trim$(cboMonth.Text)
   Else
      blnAdd = False
      sCode = Trim$(cboMonth.Text)
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   strConfirm = "N"
   If blnAdd Then
      If Not Insert_ToDB(strConfirm) Then GoTo BEFORE_EXIT
      If strConfirm = "Y" Then
         If Not Insert_ToDB(strConfirm) Then GoTo BEFORE_EXIT
      Else
         'GoTo BEFORE_EXIT
      End If
   Else
      If Not Update_ToDB(strConfirm) Then GoTo BEFORE_EXIT
      If strConfirm = "Y" Then
         If Not Update_ToDB(strConfirm) Then GoTo BEFORE_EXIT
      Else
         'GoTo BEFORE_EXIT
      End If
   End If
   
   mScreenMode.Mode = Ready
   Call bSetUI(mScreenMode.Mode)
   
   If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.name): GoTo BEFORE_EXIT
'      If Errcode = RET_DATA_NOT_FOUND Or Errcode = ERR_CODE_NO_DATA Then
'         Call GetResMsg(0, "เงื่อนไขที่เลือก ยังไม่เคยบันทึกราคาประมาณการเครื่องจักรกล " & vbNewLine & "กรุณาเพิ่มรายการเครื่องจักรกล", , vbInformation, MSG_TITLE_INFORMATION)
'      End If
   Call Enbled_Command(Errcode)
   Call LockScreenDisPlay(True)
   Call Change_CmdSelect(command_Clear)
   Call Set_Focus_Grid(blnAdd, sCode)
   Call FillData
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.enabled Then grdEX.SetFocus
   Else
      If cmdAdd.enabled Then cmdAdd.SetFocus
   End If
   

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

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.name Then
         UI.enabled = Not pBlnEnabled
      Else
         UI.enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is GridEX Then
      UI.enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Set_Focus_Grid(ByVal blnAdd As Boolean, ByVal sData As String)
On Error GoTo ErrHandle
Dim lngResult As Long

If blnAdd Then   ' Case   Add

   lngResult = mCArray.FindItem(CONST_MONTH, sData)
   If lngResult > 0 Then
      grdEX.row = lngResult
   End If
   
Else     'Case Update
   lngResult = mCArray.FindItem(CONST_MONTH, sData)
   If lngResult > 0 Then
      grdEX.row = lngResult
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSelect.tag = "SEARCH"
   
   mScreenMode.Mode = Initial
   Call InitForm_Style(Me, True, True, True)
   Call AddItem
   Call InitGrid
   Call bSetUI(mScreenMode.Mode)
   Call Change_CmdSelect(command_Select)
   
   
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

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะแก้ไขเอกสาร", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
m_TotalWidth = 21
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = False
mCGridEx.Rebind
grdEX.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub AddItem()
On Error GoTo ErrHandle
 Dim i As Long
   
   cboMonth.Clear
   For i = 1 To 12
      cboMonth.AddItem (LongMonthTH(i))
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   err.Raise gErrhandler.LastErrNo, "AddItem", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

    If Not mCArray Is Nothing Then Set mCArray = Nothing
    If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmEMSS491 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mScreenMode.Mode <> Add And mScreenMode.Mode <> Initial Then
   Call FillData
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mScreenMode.Mode <> Add And mScreenMode.Mode <> Initial Then
   Call FillData
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
Dim i As Long
Dim sMonth As String
If mCArray.ItemCount > 0 Then
   If mScreenMode.Mode <> Add And mScreenMode.Mode <> Initial Then
      sMonth = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_MONTH))
      For i = 1 To 12
         If Trim$(sMonth) = LongMonthTH(i) Then
            cboMonth.listindex = i - 1
            Exit For
         End If
      Next
     txtRemark.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_REMARK)
     If Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_STATUS_LOCK)) = gConstNotEDIT_DOC Then
         CheckEdit.value = CHK_TRUE
     Else
         CheckEdit.value = CHK_FALSE
     End If
   End If
   
Else
   CheckEdit.value = CHK_FALSE
   cboMonth.listindex = -1
   txtRemark.Text = ""
      
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub


