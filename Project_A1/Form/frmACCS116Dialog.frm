VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS116Dialog 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Import ข้อมูลการจัดสรรเงินงบประมาณ [frmACCS116]"
   ClientHeight    =   1425
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5340
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1425
   ScaleWidth      =   5340
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   3840
      TabIndex        =   5
      Top             =   900
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelectFile 
      Caption         =   "..."
      Height          =   315
      Left            =   4800
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   360
      Width           =   375
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "Import"
      Height          =   375
      Left            =   150
      TabIndex        =   2
      Top             =   900
      Width           =   1335
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   4680
      TabIndex        =   0
      Top             =   2760
      Width           =   1215
   End
   Begin EMS.SmartTextBox txtImportFilePath 
      Height          =   315
      Left            =   1260
      TabIndex        =   4
      Top             =   360
      Width           =   3420
      _ExtentX        =   6033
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
   Begin MSComDlg.CommonDialog DlgImportCSV 
      Left            =   4740
      Top             =   270
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Label lblImportPath 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ที่อยู่ Import ไฟล์"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   90
      TabIndex        =   1
      Top             =   405
      Width           =   1125
   End
End
Attribute VB_Name = "frmACCS116Dialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS116"
Private Const SCREEN_ID = "ACCS116"
Private Const TITLE_NAME = "Import ข้อมูลการจัดสรรเงินงบประมาณ (Dialog)"

Private mBudgetYear As String
Private mPeriod As String

Private Enum EXP_DATA
   E_EXP_CODE
   E_EXP_NAME
   E_EXP_AMT
   E_COUNT
End Enum

Dim OwerForm As Form
Dim mImported As Boolean

Dim FSObject As FileSystemObject
Dim blnEOF As Boolean

Public Property Let P_SET_OWNER(frm As Form)
   Set OwerForm = frm
End Property

Public Property Get P_IMPORTED() As Boolean
   P_IMPORTED = mImported
End Property

Private Function DoExit() As Boolean
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Function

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

Private Function FoundDdbQuate(LineSample) As Boolean
On Error GoTo ErrHandle
Dim i As Integer

FoundDdbQuate = False

   For i = 1 To Len(LineSample)
      If Mid$(LineSample, i, 1) = """" Then
         FoundDdbQuate = True
         GoTo BEFORE_EXIT
      End If
   Next i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FoundDdbQuate")
   Err.Raise gErrhandler.LastErrNo, "FoundDdbQuate", gErrhandler.LastErrMsg
End Function

Private Function GetStringInColumn(ByVal LineSample As String, ByVal column As Integer, Optional ByRef iColumnCount As Integer) As String
On Error GoTo ErrHandle
Dim i As Integer
Dim sStringReturn As String
Dim iStart As Integer
Dim iStop As Integer
Dim bFoundQuateFirst As Boolean
Dim bFoundCommaFirst As Boolean
Dim iStrLenght As Integer
Dim iColumnIndex As Integer

Dim char As String

Dim bFoundQuateStart As Boolean
Dim bFoundQuateStop As Boolean

iStart = 0
iStop = 0
bFoundQuateFirst = False
bFoundCommaFirst = False

bFoundQuateStart = False
bFoundQuateStop = False

iStrLenght = 0
iColumnIndex = 0
char = ""
GetStringInColumn = ""

Dim inputLenght As Integer

   For i = 1 To Len(LineSample) + 1
      char = Mid$(LineSample, i, 1)

      If iStart = 0 Then
         iStart = i
      End If

      If char = """" Then
         If Not bFoundQuateStart Then
            bFoundQuateStart = True
         Else
            bFoundQuateStop = True
         End If
      ElseIf char = "," Then
         If Not bFoundQuateStart Then
            iStop = i

         ElseIf bFoundQuateStart And Not bFoundQuateStop Then
         ElseIf bFoundQuateStart And bFoundQuateStop Then
            iStop = i

         End If
      End If

      If i = Len(LineSample) Then
         iStop = Len(LineSample) + 1
      End If

      If Not iStart = 0 And Not iStop = 0 Then
         If Mid$(LineSample, iStop, 1) = "," Or i = Len(LineSample) Then
            iStrLenght = (iStop - iStart)
            
            sStringReturn = Mid$(LineSample, iStart, iStrLenght)
            If iColumnIndex = column - 1 Then
               sStringReturn = Replace$(sStringReturn, """", "")
               GetStringInColumn = sStringReturn

               GoTo BEFORE_EXIT
            Else
               iStart = i
               iStop = 0

               bFoundQuateStart = False
               bFoundQuateStop = False
            End If
            
            iStart = iStart + 1
         Else
            iStop = i
         End If
      End If

      If char = "," Then
         If Not bFoundQuateStart Then
            iColumnIndex = iColumnIndex + 1
         ElseIf bFoundQuateStart And Not bFoundQuateStop Then
         ElseIf bFoundQuateStart And bFoundQuateStop Then
            iColumnIndex = iColumnIndex + 1
         End If
      End If

   Next i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetStringInColumn")
   Err.Raise gErrhandler.LastErrNo, "GetStringInColumn", gErrhandler.LastErrMsg
End Function

Private Function GetImportFileColumnCount(LineSample) As Integer
On Error GoTo ErrHandle
Dim StrLenght As Integer
Dim i As Integer
Dim char As String
Dim Colcount As String
Dim ColumnCount As Integer

Dim FoundQuate As Boolean

GetImportFileColumnCount = 0

   StrLenght = Len(LineSample)

   For i = 1 To StrLenght
      char = Mid(LineSample, i, 1)
      If char = "," And Not FoundQuate Then
         ColumnCount = ColumnCount + 1
      ElseIf char = """" Then
         FoundQuate = Not FoundQuate
      End If
   Next i

GetImportFileColumnCount = ColumnCount
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetImportFileColumnCount")
   Err.Raise gErrhandler.LastErrNo, "GetImportFileColumnCount", gErrhandler.LastErrMsg
End Function

Private Function IsNullLine(LineSample As String) As Boolean
On Error GoTo ErrHandle
Dim ColumnCount As Integer
Dim i As Integer

IsNullLine = False

   ColumnCount = GetImportFileColumnCount(LineSample)
   For i = 1 To ColumnCount + 1
      If Not GetStringInColumn(LineSample, i) = "" Then GoTo BEFORE_EXIT
   Next i

IsNullLine = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsNullLine")
   Err.Raise gErrhandler.LastErrNo, "IsNullLine", gErrhandler.LastErrMsg
End Function

Private Function ImportBranch(ReadImport As TextStream, _
                              ByRef mCarrayImport As CgrdArray, _
                              ByRef pSASD As Long, _
                              ByRef OrgCount As Integer) As Boolean
On Error GoTo ErrHandle
Dim i As Integer
Dim ColumnCount As Integer
Dim TempData As String
Dim ExpCode() As String
Dim DataLineIndex As Integer

Dim ColumnIndex As Integer
Dim ExpCodeIndex As Integer
Dim pData() As String

Dim orgCode() As String

Set mCarrayImport = New CgrdArray

Dim StrTempLine As String
Dim StrTempPrevLine As String

ImportBranch = False

   While (Not ReadImport.AtEndOfLine)
      StrTempLine = ReadImport.ReadLine()
      If Not IsNullLine(StrTempLine) Then

         If i = 0 Then
            mBudgetYear = GetStringInColumn(StrTempLine, 2)

            If Not OwerForm.P_BUDGET_YEAR = mBudgetYear Then
               Call MsgBox("ปีงบประมาณที่เลือก กับปีงบประมาณไฟล์นำเข้า ไม่ตรงกัน", vbCritical, MSG_TITLE_CRITICAL)
               GoTo BEFORE_EXIT
            End If

            If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT

         ElseIf i = 1 Then
            mPeriod = GetStringInColumn(StrTempLine, 2)
         ElseIf i = 3 Then
            If GetStringInColumn(StrTempLine, 1) = "รหัสหน่วยงาน" Then
               ColumnCount = GetImportFileColumnCount(StrTempLine)
               ReDim ExpCode(ColumnCount) As String
               ReDim ExpName(ColumnCount) As String

               For ColumnIndex = 1 To ColumnCount + 1
                  TempData = GetStringInColumn(StrTempPrevLine, ColumnIndex)
                  If Not (Trim$(TempData) = "" Or Trim$(TempData) = ",") Then
                     ExpCode(ExpCodeIndex) = TempData

                     If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_MAS_CODE", ExpCode(ExpCodeIndex), ExpCodeIndex) Then GoTo BEFORE_EXIT

                     ExpCodeIndex = ExpCodeIndex + 1
                  End If
               Next ColumnIndex

               If Not SASDAddVar(gSaSc, pSASD, "EXP_MAS_COUNT", ExpCodeIndex) Then GoTo BEFORE_EXIT

            Else
               Call MsgBox("ไม่พบรายการค่าใช้จ่าย ในไฟล์นำเข้า กรุณาตรวจสอบรูปแบบไฟล์นำเข้า", vbCritical, MSG_TITLE_CRITICAL)
               GoTo BEFORE_EXIT
            End If

         ElseIf i > 3 Then
            ReDim pData(0 To 2) As String
            Call mCarrayImport.Init(EXP_DATA.E_COUNT)
            ColumnCount = GetImportFileColumnCount(StrTempLine)

            TempData = GetStringInColumn(StrTempLine, 1)
            If Not TempData = "" Then
               ReDim Preserve orgCode(OrgCount) As String

               orgCode(OrgCount) = TempData
            End If

            If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_CODE", orgCode(OrgCount), OrgCount) Then GoTo BEFORE_EXIT

            For ColumnIndex = 6 To ColumnCount + 1
               pData(0) = ExpCode(ColumnIndex - 6)
               pData(1) = ""
               pData(2) = GetStringInColumn(StrTempLine, ColumnIndex)

               If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_CODE", ExpCode(ColumnIndex - 6), OrgCount, ColumnIndex - 6) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_AMT", Unformat_Money(pData(2)), OrgCount, ColumnIndex - 6) Then GoTo BEFORE_EXIT
            Next ColumnIndex

            If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_COUNT", ExpCodeIndex, OrgCount) Then GoTo BEFORE_EXIT

            OrgCount = OrgCount + 1
         End If

         i = i + 1
         StrTempPrevLine = StrTempLine
      End If
   Wend

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT

ImportBranch = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportBranch")
   Err.Raise gErrhandler.LastErrNo, "ImportBranch", gErrhandler.LastErrMsg
End Function

Private Function ImportCenter(ReadImport As TextStream, _
                              ByRef mCarrayImport As CgrdArray, _
                              ByRef pSASD As Long, _
                              ByRef OrgCount As Integer) As Boolean
On Error GoTo ErrHandle
Dim i As Integer
Dim ColumnCount As Integer
Dim TempData As String
Dim ExpCode() As String
Dim DataLineIndex As Integer

Dim ColumnIndex As Integer
Dim ExpCodeIndex As Integer
Dim pData() As String

Dim orgCode() As String

Set mCarrayImport = New CgrdArray

Dim StrTempLine As String
Dim StrTempPrevLine As String
   
ImportCenter = False

   While (Not ReadImport.AtEndOfLine)
      StrTempLine = ReadImport.ReadLine()
      If Not IsNullLine(StrTempLine) Then

         If i = 0 Then
            mBudgetYear = GetStringInColumn(StrTempLine, 2)

            If Not OwerForm.P_BUDGET_YEAR = mBudgetYear Then
               Call MsgBox("ปีงบประมาณที่เลือก กับปีงบประมาณไฟล์นำเข้า ไม่ตรงกัน", vbCritical, MSG_TITLE_CRITICAL)
               GoTo BEFORE_EXIT
            End If

            If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT

'         ElseIf i = 1 Then
'            mPeriod = GetStringInColumn(StrTempLine, 2)
         ElseIf i = 2 Then
            If GetStringInColumn(StrTempLine, 1) = "รหัสหน่วยงาน" Then
               ColumnCount = GetImportFileColumnCount(StrTempLine)
               ReDim ExpCode(ColumnCount) As String
               ReDim ExpName(ColumnCount) As String

               For ColumnIndex = 4 To ColumnCount + 1
                  TempData = GetStringInColumn(StrTempPrevLine, ColumnIndex)
                  If Not (Trim$(TempData) = "" Or Trim$(TempData) = ",") Then
                     ExpCode(ExpCodeIndex) = TempData

                     If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_MAS_CODE", ExpCode(ExpCodeIndex), ExpCodeIndex) Then GoTo BEFORE_EXIT

                     ExpCodeIndex = ExpCodeIndex + 1
                  End If
               Next ColumnIndex

               If Not SASDAddVar(gSaSc, pSASD, "EXP_MAS_COUNT", ExpCodeIndex) Then GoTo BEFORE_EXIT

            Else
               Call MsgBox("ไม่พบรายการค่าใช้จ่าย ในไฟล์นำเข้า กรุณาตรวจสอบรูปแบบไฟล์นำเข้า", vbCritical, MSG_TITLE_CRITICAL)
               GoTo BEFORE_EXIT
            End If

         ElseIf i > 2 Then
            ReDim pData(0 To 2) As String
            Call mCarrayImport.Init(EXP_DATA.E_COUNT)
            ColumnCount = GetImportFileColumnCount(StrTempLine)

            TempData = GetStringInColumn(StrTempLine, 1)
            If Not TempData = "" Then
               ReDim Preserve orgCode(OrgCount) As String

               orgCode(OrgCount) = TempData
            End If

            If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_CODE", orgCode(OrgCount), OrgCount) Then GoTo BEFORE_EXIT

            For ColumnIndex = 4 To ColumnCount + 1
               pData(0) = ExpCode(ColumnIndex - 4)
               pData(1) = ""
               pData(2) = GetStringInColumn(StrTempLine, ColumnIndex)

               If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_CODE", ExpCode(ColumnIndex - 4), OrgCount, ColumnIndex - 4) Then GoTo BEFORE_EXIT
               If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_AMT", Unformat_Money(pData(2)), OrgCount, ColumnIndex - 4) Then GoTo BEFORE_EXIT
            Next ColumnIndex

            If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_COUNT", ExpCodeIndex, OrgCount) Then GoTo BEFORE_EXIT

            OrgCount = OrgCount + 1
         End If

         i = i + 1
         StrTempPrevLine = StrTempLine
      End If
   Wend
  
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT

   
ImportCenter = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportCenter")
   Err.Raise gErrhandler.LastErrNo, "ImportCenter", gErrhandler.LastErrMsg
End Function

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim i As Integer
Dim ColumnCount As Integer
Dim TempData As String
Dim ExpCode() As String
Dim DataLineIndex As Integer

Dim ColumnIndex As Integer
Dim ExpCodeIndex As Integer
Dim pData() As String

Dim orgCode() As String
Dim OrgCount As Integer

Dim mCarrayImport As CgrdArray
Dim mCOrg As clsOrg

Set mCOrg = New clsOrg
Set mCarrayImport = New CgrdArray

Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

   mImported = False

   If txtImportFilePath.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblImportPath.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdSelectFile.Visible = True And cmdSelectFile.Enabled = True Then
         cmdSelectFile.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Dim ReadImport As TextStream
   Set FSObject = New FileSystemObject

   Dim StrTempLine As String
   Dim StrTempPrevLine As String

   If Not FSObject.FileExists(txtImportFilePath.text) Then
      Call MsgBox("ไม่พบ File" & vbNewLine & txtImportFilePath.text, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   Set ReadImport = FSObject.OpenTextFile(txtImportFilePath.text, ForReading, False)

   i = 0
   DataLineIndex = 1
   ExpCodeIndex = 0

   sServiceName = "A1_ImpBudgetFile"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If OwerForm.tag = "ACCS133" Then
      If Not ImportBranch(ReadImport, mCarrayImport, pSASD, OrgCount) Then GoTo BEFORE_EXIT
   ElseIf OwerForm.tag = "ACCS131" Then
      If Not ImportCenter(ReadImport, mCarrayImport, pSASD, OrgCount) Then GoTo BEFORE_EXIT
   End If
      

   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", Trim$(str$(OrgCount))) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
Dim outOrgID As String
Dim outOrgCodeName As String

Dim lngOrgID As Long
Dim lngOrgCodeName As Long

Dim sOrgID As String
Dim sOrgCodeName As String

Dim mCArray As CgrdArray
Set mCArray = New CgrdArray
Call mCArray.Init(EXP_DATA.E_COUNT)

Dim lngDRowCnt As Long
Dim LastOrgID As String
Dim LastOrgCodeName As String
Dim cls As clsPipeData
Set cls = New clsPipeData

   With cls
      lngOrgID = 1
      lngOrgCodeName = 1
   
      outOrgID = SASDGetValue(gSaSc, rcode, "ORG_ID")
      outOrgCodeName = SASDGetValue(gSaSc, rcode, "ORG_CODE_NAME")
      lngDRowCnt = Val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
      
      Call .Init(gSaSc, ColumnPipe, lngDRowCnt, EXP_DATA.E_COUNT, rcode)
      
      Call .SetValue(EXP_DATA.E_EXP_CODE, "EXP_CODE")
      Call .SetValue(EXP_DATA.E_EXP_NAME, "EXP_NAME")
      Call .SetValue(EXP_DATA.E_EXP_AMT, "AMOUNT")
      
      sOrgID = GetParam(outOrgID, 1, False)
      sOrgCodeName = GetParam(outOrgCodeName, 1, False)
      
      LastOrgID = sOrgID
      LastOrgCodeName = sOrgCodeName
      
      ReDim pData(EXP_DATA.E_COUNT) As String
      
      For i = 0 To lngDRowCnt + 1
CONTINUE:
            
         If sOrgID = LastOrgID And i <> 0 Then
            mCArray.Add pData
         ElseIf i > 0 Then
            If Not OwerForm.Rx_GRID_DATA(LastOrgID, mCArray, LastOrgCodeName) Then
               MsgBox "ไฟล์นำเข้า ไม่ถูกต้อง", vbCritical, MSG_TITLE_CRITICAL
               GoTo BEFORE_EXIT
            End If
            mCArray.Clear
            
            LastOrgID = sOrgID
            LastOrgCodeName = sOrgCodeName
            
            GoTo CONTINUE:
            
         End If
         
         sOrgID = GetParam(outOrgID, lngOrgID, blnEOF)
         sOrgCodeName = GetParam(outOrgCodeName, lngOrgCodeName, blnEOF)
         
         pData(EXP_DATA.E_EXP_CODE) = .GetValue(EXP_DATA.E_EXP_CODE)
         pData(EXP_DATA.E_EXP_NAME) = .GetValue(EXP_DATA.E_EXP_NAME)
         pData(EXP_DATA.E_EXP_AMT) = Format_Money(.GetValue(EXP_DATA.E_EXP_AMT))
                  
      Next i
   End With
   
   mImported = True
   
   Call DoExit

BEFORE_EXIT:
   If Not FSObject Is Nothing Then Set FSObject = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelectFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim PathFile As String

   Call SelectFile(PathFile)
   txtImportFilePath.text = PathFile

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelectFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectFile(PathName As String)
On Error GoTo ErrHandle

   DlgImportCSV.filename = ""
   DlgImportCSV.DialogTitle = "ระบุชื่อ File"
   DlgImportCSV.InitDir = gAppPathReport
   DlgImportCSV.DefaultExt = "csv"
   DlgImportCSV.Flags = cdlOFNOverwritePrompt
   DlgImportCSV.Filter = "CSV (*.csv)|*.csv"
   DlgImportCSV.FilterIndex = 1
   DlgImportCSV.ShowOpen

   PathName = DlgImportCSV.filename

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFIle")
   Err.Raise gErrhandler.LastErrNo, "SelectFIle", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = "นำเข้าข้อมูล " & frmMain.lblScreenName.Caption & Space(1) & "[" & SCREEN_ID & "]"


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
   Set frmACCS116Dialog = Nothing
   If Not OwerForm Is Nothing Then Set OwerForm = Nothing
   If Not FSObject Is Nothing Then Set FSObject = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
