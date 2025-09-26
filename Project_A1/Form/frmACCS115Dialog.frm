VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS115Dialog 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Export ข้อมูลการจัดสรรเงินงบประมาณ [frmACCS115]"
   ClientHeight    =   1335
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1335
   ScaleWidth      =   5985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   330
      Left            =   4560
      TabIndex        =   4
      Top             =   885
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelectFile 
      Caption         =   "..."
      Height          =   315
      Left            =   5430
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   360
      Width           =   405
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "Export"
      Height          =   330
      Left            =   210
      TabIndex        =   3
      Top             =   885
      Width           =   1335
   End
   Begin EMS.SmartTextBox txtToFile 
      Height          =   315
      Left            =   1440
      TabIndex        =   1
      Top             =   360
      Width           =   3960
      _ExtentX        =   6985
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
   Begin MSComDlg.CommonDialog dlgExportCSV 
      Left            =   2745
      Top             =   810
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Label lblExportPath 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ที่อยู่ Export ไฟล์"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   210
      TabIndex        =   0
      Top             =   420
      Width           =   1140
   End
End
Attribute VB_Name = "frmACCS115Dialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS115"
Private Const SCREEN_ID = "ACCS115"
Private Const TITLE_NAME = "Export ข้อมูล การจัดสรรเงินงบประมาณ (Dialog)"
Private CountAct As Long

Private mGrdData As CgrdArray
Private mBudgetYear As String
Private mPeriod As String

Private mFormCenterBudget As Boolean

Private Const ORG_ROW_TYPE As String = "R"
Private Const ORG_COLUMN_TYPE As String = "C"

Private mColumnTag() As String
Private mColumnCaption() As String
Private mExportType As String
Private mBlnExportSuccess As Boolean

Public Property Let P_EXPORT_TYPE(val As String)
   mExportType = val
End Property

Public Property Let P_GRD_DATA(sExportArrayData As CgrdArray)
   Call CloneCGridArray(sExportArrayData, mGrdData)
End Property

Public Property Let P_FROM_CENTER_BUDGET(bFromCenterBudget As Boolean)
   mFormCenterBudget = bFromCenterBudget
End Property

Public Property Let P_COLUMN_TAG(sColumnTag() As String)
Dim i As Integer
ReDim mColumnTag(UBound(sColumnTag)) As String

   For i = LBound(sColumnTag) To UBound(sColumnTag)
      mColumnTag(i) = sColumnTag(i)
   Next i

End Property

Public Property Let P_COLUMN_CAPTION(sColumnCaption() As String)
Dim i As Integer
ReDim mColumnCaption(UBound(sColumnCaption)) As String

   For i = LBound(sColumnCaption) To UBound(sColumnCaption)
      mColumnCaption(i) = sColumnCaption(i)
   Next i

End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
End Property

Public Property Let P_PERIOD(sPeriod As String)
   mPeriod = sPeriod
End Property

Public Property Get isExportSuccess() As Boolean
   isExportSuccess = mBlnExportSuccess
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelectFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelectFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Export_Center() As Boolean
On Error GoTo ErrHandle

Export_Center = False

Dim i As Integer
Dim ExportLines() As String
Dim ExportLinesArray As CgrdArray
Set ExportLinesArray = New CgrdArray

Dim j As Integer
Dim Cnt As Integer
Dim TmpOrgCodeName As String
Dim TmpOrgCode As String
Dim TmpOrgName As String

Dim ColumnName() As String

ReDim ExportLines(mGrdData.ColumnCount) As String
ReDim ColumnName(mGrdData.ColumnCount) As String

Dim MinusColumn As Integer

   If txtToFile.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " ชื่อไฟล์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtToFile.Visible = True And txtToFile.Enabled = True Then
         txtToFile.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call ExportLinesArray.Init(mGrdData.ColumnCount)
   ExportLinesArray.Clear

   '1st Line
   
   ExportLines(0) = "ปีงบประมาณ"
   ExportLines(1) = mBudgetYear
   
   ExportLinesArray.Add ExportLines
   
   '2rd Line (EXP_CODE)
   ReDim ExportLines(mGrdData.ColumnCount) As String

   If mExportType <> ORG_COLUMN_TYPE Then
      Cnt = 2
      For i = 3 To UBound(mColumnTag)
         If i <> 4 Then
            ExportLines(Cnt) = mColumnTag(i)
            Cnt = Cnt + 1
         End If
      Next i
   End If
   
   ExportLinesArray.Add ExportLines
   
   '3th Line (COLUMN_NAME)
   ReDim ExportLines(mGrdData.ColumnCount) As String
   
   If mExportType <> ORG_COLUMN_TYPE Then
      ExportLines(0) = "รหัสหน่วยงาน"
      ExportLines(1) = "ชื่อหน่วยงาน"
      
      Cnt = 2
      For i = 3 To UBound(mColumnCaption)
         If i <> 4 Then
            ExportLines(Cnt) = mColumnCaption(i)
            Cnt = Cnt + 1
         End If
      Next i
      
      MinusColumn = 1
   Else
      ExportLines(0) = ""
      
      For i = 1 To UBound(mColumnCaption)
         ExportLines(i) = mColumnCaption(i)
      Next i
      
      MinusColumn = 0
   End If
   
   ExportLinesArray.Add ExportLines

   For i = 1 To mGrdData.ItemCount - MinusColumn
      If mExportType <> ORG_COLUMN_TYPE Then
         TmpOrgCodeName = mGrdData(i, 2)
         TmpOrgCode = Mid$(TmpOrgCodeName, 1, 3)
         TmpOrgName = Trim$(Mid$(TmpOrgCodeName, 8, Len(TmpOrgCodeName)))
   
         ExportLines(0) = TmpOrgCode
         ExportLines(1) = TmpOrgName
         
         Cnt = 2
         For j = 3 To mGrdData.ColumnCount - 1 - 4
            If j <> 4 Then
               ExportLines(Cnt) = mGrdData(i, j)
               Cnt = Cnt + 1
            End If
         Next j
      Else
         TmpOrgCodeName = mGrdData(i, 0)
         ExportLines(0) = TmpOrgCodeName
         
         Cnt = 1
         For j = 1 To mGrdData.ColumnCount - 1
            ExportLines(Cnt) = mGrdData(i, j)
            Cnt = Cnt + 1
         Next j
      End If
      
      ExportLinesArray.Add ExportLines
   Next i
   
   If Not ExportFile.ExportFile(txtToFile.text, ColumnName(), ExportLinesArray) Then GoTo BEFORE_EXIT

   Export_Center = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Export_Center")
   Err.Raise gErrhandler.LastErrNo, "Export_Center", gErrhandler.LastErrMsg
End Function

Private Function Export_Branch() As Boolean
On Error GoTo ErrHandle

Export_Branch = False

Dim i As Integer
Dim ExportLines() As String
Dim ExportLinesArray As CgrdArray
Set ExportLinesArray = New CgrdArray

Dim j As Integer
Dim TmpOrgCodeName As String
Dim TmpOrgCode As String
Dim TmpOrgName As String
Dim Cnt As Integer

Dim ColumnName() As String

ReDim ExportLines(mGrdData.ColumnCount) As String
ReDim ColumnName(mGrdData.ColumnCount) As String

Dim MinusColumn As Integer

   If txtToFile.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " ชื่อไฟล์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtToFile.Visible = True And txtToFile.Enabled = True Then
         txtToFile.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call ExportLinesArray.Init(mGrdData.ColumnCount)
   ExportLinesArray.Clear

   '1st Line
   
   ExportLines(0) = "ปีงบประมาณ"
   ExportLines(1) = mBudgetYear
   
   ExportLinesArray.Add ExportLines
   
   '2nd Line
   ExportLines(0) = "งวดที่"
   ExportLines(1) = mPeriod
   
   ExportLinesArray.Add ExportLines

   '3rd Line (EXP_CODE)
   ReDim ExportLines(mGrdData.ColumnCount) As String
   
   If mExportType <> ORG_COLUMN_TYPE Then
      Cnt = 2
      For i = 2 To UBound(mColumnTag)
         If i < 5 Or i > 6 Then
            ExportLines(Cnt) = mColumnTag(i)
            Cnt = Cnt + 1
         End If
      Next i

   End If
   ExportLinesArray.Add ExportLines
   
   '4th Line (COLUMN_NAME)
   ReDim ExportLines(mGrdData.ColumnCount) As String
   
   If mExportType <> ORG_COLUMN_TYPE Then
      ExportLines(0) = "รหัสหน่วยงาน"
      ExportLines(1) = "ชื่อหน่วยงาน"
   
      Cnt = 2
      For i = 2 To UBound(mColumnCaption)
         If i < 5 Or i > 6 Then
            ExportLines(Cnt) = mColumnCaption(i)
            Cnt = Cnt + 1
         End If
      Next i
         
      MinusColumn = 1
   Else
      ExportLines(0) = ""
      
      For i = 1 To UBound(mColumnCaption)
            ExportLines(i) = mColumnCaption(i)
      Next i
      
      MinusColumn = 0
   End If

   
   ExportLinesArray.Add ExportLines

   For i = 1 To mGrdData.ItemCount - MinusColumn
      
      If mExportType <> ORG_COLUMN_TYPE Then
         TmpOrgCodeName = mGrdData(i, 1)
         TmpOrgCode = Mid$(TmpOrgCodeName, 1, 3)
         TmpOrgName = Trim$(Mid$(TmpOrgCodeName, 8, Len(TmpOrgCodeName)))
   
         ExportLines(0) = TmpOrgCode
         ExportLines(1) = TmpOrgName
   
         Cnt = 2
         For j = 2 To mGrdData.ColumnCount - 1
            If j < 5 Or j > 6 Then
               ExportLines(Cnt) = mGrdData(i, j)
               Cnt = Cnt + 1
            End If
         Next j
      
      Else
         TmpOrgCodeName = mGrdData(i, 0)
   
         ExportLines(0) = TmpOrgCodeName
         
         For j = 1 To mGrdData.ColumnCount - 1
            ExportLines(j) = mGrdData(i, j)
         Next j
         
      End If
      
      ExportLinesArray.Add ExportLines
   Next i
   
   If Not ExportFile.ExportFile(txtToFile.text, ColumnName(), ExportLinesArray) Then GoTo BEFORE_EXIT

   Export_Branch = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Export_Branch")
   Err.Raise gErrhandler.LastErrNo, "Export_Branch", gErrhandler.LastErrMsg
End Function

Private Function StartWith(pData As String, pSrhData As String) As Boolean
On Error GoTo ErrHandle
StartWith = False
   
   If Not Mid$(pData, 1, Len(pSrhData)) = pSrhData Then
      GoTo BEFORE_EXIT
   End If
   
StartWith = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StartWith")
   Err.Raise gErrhandler.LastErrNo, "StartWith", gErrhandler.LastErrMsg
End Function

Private Function EndWith(pData As String, pSrhData As String) As Boolean
On Error GoTo ErrHandle
EndWith = False
   
   If Len(pData) < Len(pSrhData) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Mid$(pData, Len(pData) - Len(pSrhData) + 1, Len(pSrhData)) = pSrhData Then
      GoTo BEFORE_EXIT
   End If
   
EndWith = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EndWith")
   Err.Raise gErrhandler.LastErrNo, "EndWith", gErrhandler.LastErrMsg
End Function

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtToFile.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblExportPath.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdSelectFile.Visible = True And cmdSelectFile.Enabled = True Then
         cmdSelectFile.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Not (EndWith(Trim$(txtToFile.text), ".csv") Or EndWith(Trim$(txtToFile.text), ".CSV")) Then
'      txtToFile.text = txtToFile.text + ".csv"
'   End If
   
   If mFormCenterBudget Then
      mBlnExportSuccess = Export_Center
   Else
      mBlnExportSuccess = Export_Branch
   End If

   Call DoExit

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String
   
   dlgExportCSV.filename = ExtractFileName(txtToFile.text)
   dlgExportCSV.DialogTitle = "ระบุชื่อ File"
   dlgExportCSV.InitDir = gAppPathReport
'   dlgExportCSV.DefaultExt = "CSV(*.csv)|*.csv"
   dlgExportCSV.Flags = cdlOFNOverwritePrompt
   dlgExportCSV.Filter = FilterToFile
   dlgExportCSV.FilterIndex = 1
   dlgExportCSV.ShowSave
   PathName = dlgExportCSV.filename
   
   If PathName = "" Then
      GoTo BEFORE_EXIT
   Else
      txtToFile.text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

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

Private Sub Form_Load()
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = "นำออกข้อมูล " & frmMain.lblScreenName.Caption & Space(1) & "[" & SCREEN_ID & "]"

    If txtToFile.Visible And txtToFile.Enabled Then
         txtToFile.SetFocus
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
