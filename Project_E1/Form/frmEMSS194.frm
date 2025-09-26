VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS194 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   1380
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1380
   ScaleWidth      =   7425
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   6210
      TabIndex        =   9
      Top             =   930
      Width           =   1065
   End
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "..."
      Enabled         =   0   'False
      Height          =   315
      Left            =   6840
      TabIndex        =   7
      Top             =   300
      Width           =   375
   End
   Begin MSComDlg.CommonDialog exportToPdf 
      Left            =   4530
      Top             =   840
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin EMS.SmartTextBox txtFileName 
      Height          =   315
      Left            =   600
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   300
      Width           =   6165
      _ExtentX        =   10874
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
   Begin VB.CommandButton cmdExport 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   3390
      TabIndex        =   5
      Top             =   930
      Width           =   1065
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   60
      TabIndex        =   4
      Top             =   930
      Width           =   1065
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1170
      TabIndex        =   3
      Top             =   930
      Width           =   1065
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2280
      TabIndex        =   2
      Top             =   930
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   5070
      TabIndex        =   1
      Top             =   930
      Width           =   1065
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   6210
      TabIndex        =   0
      Top             =   930
      Width           =   1065
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      Caption         =   "ไฟล์"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   180
      TabIndex        =   8
      Top             =   360
      Width           =   300
   End
End
Attribute VB_Name = "frmEMSS194"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS194"
Private Const SCREEN_ID = "EMSS194"
Private Const mSCREEN_NO = "EMSS194"
Private Const TITLE_NAME = "การจัดการไฟล์กรมธรรม์"
Private Const TITLE_NAME2 = "การจัดการไฟล์ใบคู่มือจดทะเบียนรถ"
Private Const TITLE_NAME3 = "การจัดการไฟล์หนังสือรับรองการติดตั้ง GPS"
Private Const FileFilter = "PDF (*.pdf)|*.pdf"
Private iMode As Enum_ScrMode
Private iFileMode As Enum_FileMode
Private iLastMode As Enum_FileMode
Private iImpFileDataType As Enum_FileDataType

Private BUDGET_EQUIP_TYPE As String
Private m_Cancel As Boolean
Private mFileID As String
Private mFileName As String
Private mPath As String
Private tmpFileId As String
Private tmpFileName As String
Private mOldPath As String
Private mOldFileName As String
Private mBUDGET_EQUIP_TYPE As String

Public Enum Enum_FileMode
   fInitial = 1
   fAdd = 2
   fEdit = 3
   fDelete = 4
   fReady = 5
End Enum

Public Enum Enum_FileDataType
   fInsur = 1
   fRegister = 2
   fGps = 3
End Enum

Public Property Let path(value As String)
   mPath = value
End Property
Public Property Get path() As String
On Error GoTo ErrHandle

   path = mPath

   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Path")
   Err.Raise gErrhandler.LastErrNo, "PropGet_Path", gErrhandler.LastErrMsg
End Property
Public Property Let lastMode(value As Enum_FileMode)
   iLastMode = value
End Property
Public Property Get Filemode() As Enum_FileMode
On Error GoTo ErrHandle

   Filemode = iFileMode
   
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_FileMode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_FileMode", gErrhandler.LastErrMsg
End Property

Public Property Let ImpFileDataType(value As Enum_FileDataType)
   iImpFileDataType = value
End Property

Public Property Get ImpFileDataType() As Enum_FileDataType
   ImpFileDataType = iImpFileDataType
End Property

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
   
   SelectCancel = m_Cancel

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Let OldFileName(value As String)
   mOldFileName = value
End Property

Public Property Let fileName(value As String)
On Error GoTo ErrHandle
   mFileName = value
   tmpFileName = value
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_FileName")
   Err.Raise gErrhandler.LastErrNo, "PropLet_FileName", gErrhandler.LastErrMsg
End Property

Public Property Get fileName() As String
On Error GoTo ErrHandle

   fileName = mFileName
   
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_FileName")
   Err.Raise gErrhandler.LastErrNo, "PropGet_FileName", gErrhandler.LastErrMsg
End Property

Public Property Let FileID(value As String)
On Error GoTo ErrHandle
   
   mFileID = value
   tmpFileId = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_FileID")
   Err.Raise gErrhandler.LastErrNo, "PropLet_FileID", gErrhandler.LastErrMsg
End Property

Public Property Get FileID() As String
On Error GoTo ErrHandle
   
   FileID = mFileID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_FileID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_FileID", gErrhandler.LastErrMsg
End Property

Public Property Get gBUDGET_EQUIP_TYPE() As String
On Error GoTo ErrHandle
   
   gBUDGET_EQUIP_TYPE = mBUDGET_EQUIP_TYPE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBUDGET_EQUIP_TYPE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBUDGET_EQUIP_TYPE", gErrhandler.LastErrMsg
End Property

Public Property Let gBUDGET_EQUIP_TYPE(ByVal pData As String)
On Error GoTo ErrHandle
   
   mBUDGET_EQUIP_TYPE = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_gBUDGET_EQUIP_TYPE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_gBUDGET_EQUIP_TYPE", gErrhandler.LastErrMsg
End Property

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

'   If Not MyChooseClick Then GoTo BEFORE_EXIT
'   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub



Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = Add
   iFileMode = Add
   cmdBrowse.enabled = True
   cmdExport.Visible = False
   Call SetMode(Me, iMode)
   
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

Private Sub cmdBrowse_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'mFileName = SelectFile(mPath)
    Call SelectFile(mPath)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBrowse_Click")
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
   
   If iMode = edit Then
      iMode = Ready
      If InStrRev(mFileName, ".pdf") = 0 Then mFileName = mFileName & ".pdf"
      If mFileName <> "" Then txtFileName.Text = Replace(mPath & "\" & mFileName, "\\", "\")
      mFileID = tmpFileId
      mFileName = tmpFileName
   ElseIf iMode = Add Then
      iMode = initial
      txtFileName.Text = ""
      mFileID = ""
      mFileName = ""
   Else
      iMode = initial
      If mFileName <> "" Then txtFileName.Text = Replace(mPath & "\" & mFileName, "\\", "\")
      mFileID = tmpFileId
      mFileName = tmpFileName
   End If
   
   Call SetMode(Me, iMode)
   cmdBrowse.enabled = False
   Call SetButton
'   If iMode = Ready Then
'      cmdAdd.enabled = False
'      cmdExport.Visible = True
'   Else
'      cmdExport.Visible = True
'      cmdExport.enabled = False
'   End If
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim MSG As String
   If iImpFileDataType = fInsur Then
      MSG = "ไฟล์กรมธรรม์"
   ElseIf iImpFileDataType = fRegister Then
      MSG = "ไฟล์ใบคู่มือจดทะเบียนรถ"
   ElseIf iImpFileDataType = fGps Then
      MSG = "ไฟล์หนังสือรับรองการติดตั้ง GPS"
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, MSG), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

   txtFileName.Text = ""
   mPath = ""
   mFileID = ""
   mFileName = ""
   
   iFileMode = fDelete
   iMode = fDelete
   m_Cancel = False
   
   Call SetMode(Me, initial)
   Call SetButton
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtFileName.Text = ""
   iFileMode = fEdit
   iMode = edit
   Call SetMode(Me, iMode)
   cmdExport.Visible = False
   cmdBrowse.enabled = True
   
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

   If iFileMode = fDelete Then
      m_Cancel = False
   Else
      iFileMode = initial
      m_Cancel = True
   End If
   Call GetPathFileName(mPath, mFileName)
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call GetPathFileName(mPath, mFileName)
   Call MyExportFile(iImpFileDataType, mFileID, mPath, mFileName, False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyExportFile(fileDataType As Enum_FileDataType, FileID As String, filePath As String, fileName As String, alwayLoadFromServer As Boolean)
On Error GoTo ErrHandle
   Dim fs As FileSystemObject
   Dim fullPathFileName As String
   Dim fileExist As Boolean
      
   If FileID = "" Then
      Call MsgBox(GetMsg(No_Data_Found, "ไฟล์"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If fileName <> "" Then
      Set fs = New FileSystemObject
      fullPathFileName = Replace(filePath & "\" & fileName, "\\", "\")
      fileExist = fs.FileExists(fullPathFileName)
   End If

   If fileExist = False Or alwayLoadFromServer = True Then
      If fileDataType = fInsur Then
         If Not RecvInsureFile(FileID, filePath, fileName) Then GoTo BEFORE_EXIT
      ElseIf fileDataType = fRegister Then
         If Not RecvRegisterFile(FileID, filePath, fileName) Then GoTo BEFORE_EXIT
      ElseIf fileDataType = fGps Then
         If Not RecvGpsFile(FileID, filePath, fileName) Then GoTo BEFORE_EXIT
      Else
         GoTo BEFORE_EXIT
      End If
      fileExist = True
   End If

   'Open File
   If fileExist = True Then
      fileName = AnalizeFileName(filePath, fileName)
      fullPathFileName = Replace(filePath & "\" & fileName, "\\", "\")
      Call OnOpenFile(fullPathFileName)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyExportFile")
   Err.Raise gErrhandler.LastErrNo, "MyExportFile", gErrhandler.LastErrMsg
End Sub

Public Sub OpenFile(fileDataType As Enum_FileDataType, FileID As String, filePath As String, fileName As String)
On Error GoTo ErrHandle
   
   fileName = AnalizeFileName(filePath, fileName)
   Call MyExportFile(fileDataType, FileID, filePath, fileName, True)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OpenFile")
   Err.Raise gErrhandler.LastErrNo, "OpenFile", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim MSG As String
   
   If iImpFileDataType = fInsur Then
      MSG = "ไฟล์กรมธรรม์"
   ElseIf iImpFileDataType = fRegister Then
      MSG = "ไฟล์ใบคู่มือจดทะเบียนรถ"
   ElseIf iImpFileDataType = fGps Then
      MSG = "ไฟล์หนังสือรับรองการติดตั้ง GPS"
   End If
   
   If txtFileName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, MSG, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdBrowse.enabled Then cmdBrowse.SetFocus
      GoTo BEFORE_EXIT
   End If
   m_Cancel = False
   
   If iMode = Add Then
      If iImpFileDataType = fInsur Then
         mFileID = getSeqFileId()
      ElseIf iImpFileDataType = fRegister Then
         mFileID = getSeqRegisterFileId()
      ElseIf iImpFileDataType = fGps Then
         mFileID = getSeqGpsFileId()
      End If
   End If
   Call GetPathFileName(mPath, mFileName)
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   
   If iImpFileDataType = fInsur Then
      Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   ElseIf iImpFileDataType = fRegister Then
      Me.Caption = TITLE_NAME2 & Space(1) & "[" & SCREEN_ID & "]"
   ElseIf iImpFileDataType = fGps Then
      Me.Caption = TITLE_NAME3 & Space(1) & "[" & SCREEN_ID & "]"
   End If
   Me.tag = mSCREEN_NO
   
   mFileName = AnalizeFileName(mPath, mFileName)
   If mFileName <> "" Then
      If InStrRev(mFileName, ".pdf") = 0 Then mFileName = mFileName & ".pdf"
   End If
   
   If mFileID <> "" And iLastMode <> fDelete Then
      iMode = Ready
      If mFileName <> "" Then txtFileName.Text = Replace(mPath & "\" & mFileName, "\\", "\")
   ElseIf mPath <> "" And mFileID = "" Then
      iMode = Ready
      mOldPath = mPath
      mFileName = ""
      'mOldFileName = mFileName
   Else
      iMode = initial
      'If mFileName <> "" Then txtFileName.Text = mFileName
   End If
   
   
   Call SetMode(Me, iMode)
   Call SetButton
   mBUDGET_EQUIP_TYPE = ""
   
   m_Cancel = True
   BUDGET_EQUIP_TYPE = gSelectBudget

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

Private Sub GetPathFileName(ByRef path As String, ByRef fileName As String)
On Error GoTo ErrHandle

   If Len(txtFileName.Text) > 0 Then
      path = Mid$(txtFileName.Text, 1, InStrRev(txtFileName.Text, "\") - 1)
      fileName = Mid$(txtFileName.Text, InStrRev(txtFileName.Text, "\") + 1, Len(txtFileName.Text))
   Else
      path = ""
      fileName = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPathFileName")
   Err.Raise gErrhandler.LastErrNo, "GetPathFileName", gErrhandler.LastErrMsg
End Sub

Private Function AnalizeFileName(ByVal filePath As String, ByVal originalFileName As String) As String
On Error GoTo ErrHandle
   Dim fs As FileSystemObject
   Dim fileExist As Boolean
   Dim fileName As String
   Dim fullPathFileName As String
   
   fileName = originalFileName
   fileName = Replace(fileName, "/", "_")
   fileName = Replace(fileName, "\", "_")
   fileName = Replace(fileName, ":", "_")
   fileName = Replace(fileName, "*", "_")
   fileName = Replace(fileName, """", "_")
   fileName = Replace(fileName, "|", "_")
   fileName = Replace(fileName, ">", "_")
   fileName = Replace(fileName, "<", "_")
   fileName = Replace(fileName, "?", "_")
   'fileName = Replace(fileName, " ", "")
   fileName = Replace(fileName, vbCrLf, "")
   fileName = Replace(fileName, vbCr, "")
   fileName = Replace(fileName, vbLf, "")
   
   If originalFileName <> "" Then
      Set fs = New FileSystemObject
      fullPathFileName = Replace(filePath & "\" & originalFileName, "\\", "\")
      fileExist = fs.FileExists(fullPathFileName)
   End If
   
   If fileExist = True And originalFileName <> fileName Then
      Call fs.CopyFile(originalFileName, fileName)
   End If
   
   AnalizeFileName = fileName
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AnalizeFileName")
   Err.Raise gErrhandler.LastErrNo, "AnalizeFileName", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set frmEMSS194 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridCon_Detail_DblClick()
On Error GoTo ErrHandle


  ' If Not MyChooseClick Then GoTo BEFORE_EXIT


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridCon_Detail_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SetButton()
On Error GoTo ErrHandle

   cmdBrowse.enabled = False
      
'   If (mFileID <> "" Or mPath <> "") And iLastMode <> fDelete Then
'      cmdExport.enabled = True
'      cmdAdd.enabled = False
'   Else
'      cmdExport.enabled = False
'      cmdAdd.enabled = True
'   End If
   If (mFileID <> "") Then
      cmdAdd.enabled = False: cmdAdd.Visible = True
      cmdEdit.enabled = True: cmdEdit.Visible = True
      cmdDelete.enabled = True: cmdDelete.Visible = True
      cmdExport.enabled = True: cmdExport.Visible = True
   Else
      cmdAdd.enabled = True: cmdAdd.Visible = True
      cmdEdit.enabled = False: cmdEdit.Visible = True
      cmdDelete.enabled = False: cmdDelete.Visible = True
      cmdExport.enabled = False: cmdExport.Visible = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Public Function RecvInsureFile(FileID As String, path As String, fileName As String) As Boolean
On Error GoTo ErrHandle
   Dim mSmtis As clsSmtis
   Dim ErrMsg As String

   Set mSmtis = New clsSmtis

   If FileID <> "" Then
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Insure) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, path, fileName, FileID) Then
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
         Else
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
            GoTo BEFORE_EXIT
         End If

      End If
   End If

   RecvInsureFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecvInsureFile")
   Err.Raise gErrhandler.LastErrNo, "RecvInsureFile", gErrhandler.LastErrMsg
End Function

Public Function RecvRegisterFile(FileID As String, path As String, fileName As String) As Boolean
On Error GoTo ErrHandle
   Dim mSmtis As clsSmtis
   Dim ErrMsg As String
   
   Set mSmtis = New clsSmtis
   
   RecvRegisterFile = False
   
   If FileID <> "" Then
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Register) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, path & "\", fileName, FileID) Then
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
         Else
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   RecvRegisterFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecvRegisterFile")
   Err.Raise gErrhandler.LastErrNo, "RecvRegisterFile", gErrhandler.LastErrMsg
End Function

Public Function RecvGpsFile(FileID As String, path As String, ByRef fileName As String) As Boolean
On Error GoTo ErrHandle
   Dim mSmtis As clsSmtis
   Dim ErrMsg As String

   Set mSmtis = New clsSmtis
   
   RecvGpsFile = False
   
   If FileID <> "" Then
      'FileName = GenFileNamePostfix(FileName)
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Gps) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, path & "\", fileName, FileID) Then
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
         Else
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   RecvGpsFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecvGpsFile")
   Err.Raise gErrhandler.LastErrNo, "RecvGpsFile", gErrhandler.LastErrMsg
End Function

Private Function GenFileNamePostfix(fileName As String) As String
   On Error GoTo ErrHandle
   Dim sPostfix As String
   Dim lPos As Long
   
   sPostfix = modUtil.PadString(Trim(Hour(Now)), 2, "0") & modUtil.PadString(Trim(Minute(Now)), 2, "0") & modUtil.PadString(Trim(Second(Now)), 2, "0")
   lPos = InStrRev(fileName, ".")
   If lPos > 0 Then
      fileName = Mid(fileName, 1, lPos - 1) & "_" & sPostfix & Mid(fileName, lPos, Len(fileName))
   End If
   
   GenFileNamePostfix = fileName
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GenFileNamePostfix")
   Err.Raise gErrhandler.LastErrNo, "GenFileNamePostfix", gErrhandler.LastErrMsg
End Function

Private Function SelectFile(ByVal path As String, Optional bSetNewPath As Boolean = True) As String
On Error GoTo ErrHandle
   SelectFile = ""
   exportToPdf.CancelError = True
   On Error GoTo CANCEL_ERROR
   exportToPdf.fileName = mFileName
   exportToPdf.DialogTitle = "ระบุชื่อ File"
   exportToPdf.InitDir = gAppPathReport
   exportToPdf.DefaultExt = "pdf"
   exportToPdf.Flags = cdlOFNOverwritePrompt Or cdlOFNFileMustExist
   exportToPdf.Filter = FileFilter

   exportToPdf.FilterIndex = 1
   If iMode = Ready Then
      exportToPdf.ShowSave
   ElseIf iMode = Add Or iMode = edit Then
      exportToPdf.ShowOpen
   End If
   SelectFile = exportToPdf.fileName
   If bSetNewPath Then txtFileName.Text = SelectFile
   'mPath = Mid$(SelectFile, 1, InStrRev(SelectFile, "\") - 1)
   'path = mPath
   path = Mid$(SelectFile, 1, InStrRev(SelectFile, "\") - 1)
   SelectFile = Mid$(SelectFile, InStrRev(SelectFile, "\") + 1, Len(SelectFile))
   
CANCEL_ERROR:

BEFORE_EXIT:
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Function

Public Function getSeqFileId() As String
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   getSeqFileId = ""
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetInsurEquipFileId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   getSeqFileId = gSaSc.SASDGetValue(rcode, "FILE_ID")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getSeqFileId")
   Err.Raise gErrhandler.LastErrNo, "getSeqFileId", gErrhandler.LastErrMsg
End Function

Public Function getSeqRegisterFileId() As String
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   getSeqRegisterFileId = ""
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetRegisterEquipFileId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   getSeqRegisterFileId = gSaSc.SASDGetValue(rcode, "FILE_ID")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getSeqRegisterFileId")
   Err.Raise gErrhandler.LastErrNo, "getSeqRegisterFileId", gErrhandler.LastErrMsg
End Function

Public Function getSeqGpsFileId() As String
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   getSeqGpsFileId = ""
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetGpsEquipFileId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   getSeqGpsFileId = gSaSc.SASDGetValue(rcode, "FILE_ID")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getSeqGpsFileId")
   Err.Raise gErrhandler.LastErrNo, "getSeqGpsFileId", gErrhandler.LastErrMsg
End Function

