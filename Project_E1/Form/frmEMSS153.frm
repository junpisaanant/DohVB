VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0357D97A-FA53-484E-8B28-3B1BDAD37129}#5.2#0"; "SMTISC5.ocx"
Begin VB.Form frmEMSS153 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   1575
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7920
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1575
   ScaleWidth      =   7920
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdDownload 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   3480
      TabIndex        =   8
      Top             =   1035
      Width           =   1065
   End
   Begin VB.CommandButton cmdDeleteFile 
      Caption         =   "ลบไฟล์"
      Height          =   375
      Left            =   5610
      TabIndex        =   4
      Top             =   570
      Width           =   855
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2370
      TabIndex        =   7
      Top             =   1035
      Width           =   1065
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1260
      TabIndex        =   6
      Top             =   1035
      Width           =   1065
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   6720
      TabIndex        =   10
      Top             =   1035
      Width           =   1065
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   5610
      TabIndex        =   9
      Top             =   1035
      Width           =   1065
   End
   Begin VB.CommandButton cmdToFile 
      Caption         =   "..."
      Height          =   330
      Left            =   5160
      TabIndex        =   3
      Top             =   585
      Width           =   375
   End
   Begin EMS.SmartTextBox txtFile 
      Height          =   315
      Left            =   1305
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   585
      Width           =   3825
      _ExtentX        =   6747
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
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Left            =   2535
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   180
      Width           =   315
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   135
      TabIndex        =   5
      Top             =   1035
      Width           =   1065
   End
   Begin MSComDlg.CommonDialog exportToPdf 
      Left            =   7320
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Left            =   1305
      TabIndex        =   0
      Top             =   180
      Width           =   1185
      _ExtentX        =   2090
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin SMTISC5.SmarTISc SmartTisC 
      Height          =   375
      Left            =   6090
      TabIndex        =   14
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   6720
      TabIndex        =   11
      Top             =   1035
      Width           =   1065
   End
   Begin VB.Label lblFile 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ไฟล์ "
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   930
      TabIndex        =   13
      Top             =   630
      Width           =   345
   End
   Begin VB.Label lblDate 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "วันที่เริ่มใช้งาน "
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   180
      TabIndex        =   12
      Top             =   180
      Width           =   1095
   End
End
Attribute VB_Name = "frmEMSS153"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS153"
Private Const SCREEN_ID = "EMSS153"
Private Const TITLE_NAME = "เอกสารแนบท้ายความคุ้มครอง"
Private Const FilterPic = "Adobe PDF File(*.pdf)|*.pdf"

Private Const INSERT = "I"
Private Const UPDATE = "U"
Private Const Delete = "D"

Private mLock As clsLockUI
Private iMode As Enum_Mode

Private InsurCopFileID As String
Private ComCode As String
Private EffDate As String
Private FileID As String
Private NewFileID As String
Private filename As String

Public Enum Enum_Mode
   S153_Initial = 1
   S153_Add = 2
   S153_Edit = 3
   S153_Delete = 4
   S153_Ready = 5
End Enum

Public Property Let INSUR_COP_FILE_ID(pID As String)
   InsurCopFileID = pID
End Property

Public Property Let INSUR_COP_CODE(pCode As String)
   ComCode = pCode
End Property

Public Property Let FILE_ID(pFileID As String)
   FileID = pFileID
End Property

Public Property Let EFF_DATE(pDate As String)
   EffDate = pDate
End Property

Public Property Get Mode() As Enum_Mode
   Mode = iMode
End Property

'==================================== SUB PROGRAM ==============================

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   cmdDate.enabled = pFlag
   mskDate.enabled = pFlag

   cmdToFile.enabled = pFlag
   cmdDeleteFile.enabled = pFlag
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeButton(pMode As Enum_Mode)
On Error GoTo ErrHandle

      Select Case pMode
         Case S153_Initial
            cmdAdd.Visible = True: cmdAdd.enabled = True
            cmdEdit.Visible = False: cmdEdit.enabled = False
            cmdDelete.Visible = False: cmdDelete.enabled = False
            cmdSave.Visible = False: cmdSave.enabled = False
            cmdCancel.Visible = False: cmdCancel.enabled = False
            cmdExit.Visible = True: cmdExit.enabled = True
            cmdDownload.Visible = False: cmdDownload.enabled = False
            cmdDeleteFile.enabled = False:   cmdDeleteFile.Visible = False
            cmdDeleteFile.enabled = False
        Case S153_Add
            cmdAdd.Visible = True: cmdAdd.enabled = False
            cmdEdit.Visible = False: cmdEdit.enabled = False
            cmdDelete.Visible = False: cmdDelete.enabled = False
            cmdSave.Visible = True: cmdSave.enabled = True
            cmdCancel.Visible = True: cmdCancel.enabled = True
            cmdExit.Visible = False: cmdExit.enabled = False
            cmdDownload.Visible = False: cmdDownload.enabled = False
            cmdDeleteFile.enabled = False:   cmdDeleteFile.Visible = False
            cmdDeleteFile.enabled = False
        Case S153_Edit
            cmdAdd.Visible = False: cmdAdd.enabled = False
            cmdEdit.Visible = True: cmdEdit.enabled = False
            cmdDelete.Visible = False: cmdDelete.enabled = False
            cmdSave.Visible = True: cmdSave.enabled = True
            cmdCancel.Visible = True: cmdCancel.enabled = True
            cmdExit.Visible = False: cmdExit.enabled = False
            cmdDownload.Visible = False: cmdDownload.enabled = False
            cmdDeleteFile.enabled = False:   cmdDeleteFile.Visible = False
            cmdDeleteFile.enabled = False
         Case S153_Ready
            cmdAdd.Visible = True: cmdAdd.enabled = True
            cmdEdit.Visible = True: cmdEdit.enabled = True
            cmdDelete.Visible = True: cmdDelete.enabled = True
            cmdSave.Visible = False: cmdSave.enabled = False
            cmdCancel.Visible = False: cmdCancel.enabled = False
            cmdExit.Visible = True: cmdExit.enabled = True
            cmdDownload.Visible = True: cmdDownload.enabled = True
            cmdDeleteFile.enabled = True And (FileID <> ""):     cmdDeleteFile.Visible = True
            cmdDeleteFile.enabled = True
      End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeButton")
   Err.Raise gErrhandler.LastErrNo, "setMode", gErrhandler.LastErrMsg
End Sub

Private Function SelectFile(ByRef path As String)
On Error GoTo ErrHandle

   Dim PathName As String

   exportToPdf.CancelError = True
   On Error GoTo CANCEL_ERROR
   
   SelectFile = ""
   exportToPdf.filename = ""
   exportToPdf.DialogTitle = "ระบุชื่อ File"
   exportToPdf.InitDir = gAppPathReport
   exportToPdf.DefaultExt = "pdf"
   exportToPdf.Flags = cdlOFNOverwritePrompt
   exportToPdf.Filter = FilterPic
   exportToPdf.FilterIndex = 1
   
   If iMode = S153_Ready Then
      exportToPdf.ShowSave
   ElseIf iMode = S153_Add Or iMode = S153_Edit Then
      exportToPdf.CancelError = False
      exportToPdf.ShowOpen
   End If
   
   SelectFile = exportToPdf.filename
   
'   path = Mid$(SelectFile, 1, InStrRev(SelectFile, "\") - 1)
   path = exportToPdf.filename
   
   SelectFile = Mid$(SelectFile, InStrRev(SelectFile, "\") + 1, Len(SelectFile))
CANCEL_ERROR:
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Function

Private Function getSeqFileId() As String
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim sData As String
   getSeqFileId = ""
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetInsurComFileId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   getSeqFileId = gSaSc.SASDGetValue(rcode, "FILE_ID")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getSeqFileId")
   Err.Raise gErrhandler.LastErrNo, "getSeqFileId", gErrhandler.LastErrMsg
End Function

Private Function UploadFile_ToSever(ByVal sFileName As String, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis

   UploadFile_ToSever = False

   If Not mSmtis.Connect(frmGhost.SmarTISc1, Insure) Then GoTo BEFORE_EXIT
   If Not mSmtis.SendFile(frmGhost.SmarTISc1, sFileName, FileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)

   UploadFile_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "UploadFile_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function

Private Function ReplaceFile_ToSever(ByVal sFileName As String, ByVal NewFileID As Long, ByVal OldFileID As Long) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis

   ReplaceFile_ToSever = False

   If Not mSmtis.Connect(frmGhost.SmarTISc1, Insure) Then GoTo BEFORE_EXIT
   If Not mSmtis.ReplaceFile(frmGhost.SmarTISc1, sFileName, NewFileID, OldFileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(frmGhost.SmarTISc1)

   ReplaceFile_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceFile_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function

Private Function DeleteFile_FromSever(pFileID As String) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As clsSmtis
   Set mSmtis = New clsSmtis
   
   DeleteFile_FromSever = False
   
   If Trim$(pFileID) <> "" Then
      If Not mSmtis.Connect(SmartTisC, gSmtisConnectType.Insure) Then GoTo BEFORE_EXIT
      If Not mSmtis.RemoveFile(SmartTisC, pFileID) Then GoTo BEFORE_EXIT
      Call mSmtis.DisConnect(SmartTisC)
   End If

   DeleteFile_FromSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DeleteFile_FromSever")
   Err.Raise gErrhandler.LastErrNo, "DeleteImage_FromSever", gErrhandler.LastErrMsg
End Function

Private Function RecvInsureFile(FileID As String, path As String, filename As String) As Boolean
On Error GoTo ErrHandle
   RecvInsureFile = True
   Dim mSmtis As clsSmtis
   Dim ErrMsg As String
   Dim tmpPath As String
   Set mSmtis = New clsSmtis
   tmpPath = Mid(path, 1, InStrRev(path, "\"))
   If FileID <> "" Then
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Insure) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, tmpPath, filename, FileID) Then
         Else
            RecvInsureFile = False
         End If
         Call mSmtis.DisConnect(frmGhost.SmarTISc1)
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecvInsureFile")
   Err.Raise gErrhandler.LastErrNo, "RecvInsureFile", gErrhandler.LastErrMsg
End Function


Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim EFF_DATE As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_INSUR_COP_FILE_ID As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_INSUR_COP_FILE_ID As Long
   
   Dim i As Long
   Dim rowCount As Long
   Dim blnEOF As Boolean
   
   SaveData = False

   EFF_DATE = DateDMY2YMD(mskDate.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   Select Case iMode
      Case S153_Add
         If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_CODE", ComCode) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "EFF_DATE", EFF_DATE) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "FILE_ID", NewFileID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "FLAG", INSERT) Then GoTo BEFORE_EXIT
         
         If Not modUtil.CallService(gSaSc, "E1_InsInsurComFile", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
         
         out_INSUR_COP_FILE_ID = SASDGetValue(gSaSc, rcode, "INSUR_COP_FILE_ID")
         rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
         lng_INSUR_COP_FILE_ID = 1
         
         For i = 0 To rowCount - 1
            InsurCopFileID = Trim$(GetParam(out_INSUR_COP_FILE_ID, lng_INSUR_COP_FILE_ID, blnEOF))
         Next i
      
         If filename <> "" And NewFileID <> "" Then
            Call UploadFile_ToSever(filename, NewFileID)
         End If
      Case S153_Edit
         If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_FILE_ID", InsurCopFileID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "FILE_ID", IIf(NewFileID <> "", NewFileID, FileID)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "FLAG", UPDATE) Then GoTo BEFORE_EXIT
         
         If Not modUtil.CallService(gSaSc, "E1_InsInsurComFile", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
         
         If filename <> "" And NewFileID <> "" And FileID <> "" Then
            Call ReplaceFile_ToSever(filename, NewFileID, FileID)
         ElseIf filename <> "" And NewFileID <> "" Then
            Call UploadFile_ToSever(filename, NewFileID)
         End If
      Case S153_Delete
         If Not SASDAddVar(gSaSc, pSASD, "INSUR_COP_FILE_ID", InsurCopFileID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "FLAG", Delete) Then GoTo BEFORE_EXIT
         
         If Not modUtil.CallService(gSaSc, "E1_InsInsurComFile", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
         
         If FileID <> "" Then
            Call DeleteFile_FromSever(FileID)
         End If
   End Select

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Dim errcode As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   Call SetControl(False)
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   
      
   If EffDate <> "" Then
      mskDate.Text = EffDate
      iMode = S153_Ready
   Else
      iMode = S153_Initial
      mskDate.Text = gConstMskDate
   End If
   
   Call SetModeButton(iMode)
   
   If FileID <> "" Then
      cmdDownload.Visible = True: cmdDownload.enabled = True
      cmdDeleteFile.enabled = True: cmdDeleteFile.Visible = True
      txtFile.Text = FileID & ".pdf"
   Else
      cmdDownload.Visible = False: cmdDownload.enabled = False
      cmdDeleteFile.enabled = False:   cmdDeleteFile.Visible = False
      txtFile.Text = ""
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS153 = Nothing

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

'======================================= BUTTON ================================

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetControl(False)
   
   If EffDate <> "" Then
      mskDate.Text = EffDate
      iMode = S153_Ready
   Else
      iMode = S153_Add
      Call ClearField
   End If
   
   
   If FileID <> "" Then
      txtFile.Text = FileID & ".pdf"
      
      cmdDeleteFile.enabled = True
      cmdDownload.enabled = True
   Else
      cmdDeleteFile.enabled = False
      cmdDownload.enabled = False
       txtFile.Text = ""
   End If
   
   Call SetModeButton(iMode)
   
  
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = S153_Add
   Call ClearField
   Call SetModeButton(iMode)
   Call SetControl(True)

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
 '  txtFile.Text = ""
   iMode = S153_Edit
   Call SetModeButton(iMode)
   Call SetControl(True)
   mskDate.enabled = False
   cmdDate.enabled = False
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   iMode = S153_Delete
   If Not SaveData Then GoTo BEFORE_EXIT
   
   EffDate = ""
   Call ClearField
   
   iMode = S153_Initial
   Call SetModeButton(iMode)
      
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass

   If mskDate.Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDate.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not SaveData Then GoTo BEFORE_EXIT
   FileID = IIf(NewFileID <> "", NewFileID, FileID)
   EffDate = mskDate.Text

   If iMode = S153_Add Or iMode = S153_Edit Then
      iMode = S153_Ready
   Else
      iMode = S153_Initial
      Call ClearField
   End If
   
   Call SetControl(False)
   Call SetModeButton(iMode)
   txtFile.Text = FileID & ".pdf"
   Screen.MousePointer = vbDefault
   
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim path As String
   
   filename = SelectFile(path)
   txtFile.Text = path
   
   NewFileID = getSeqFileId
   EffDate = mskDate.Text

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

Private Sub cmdDeleteFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   iMode = S153_Edit
   NewFileID = ""
   
   Screen.MousePointer = vbHourglass
   
   If Not SaveData Then GoTo BEFORE_EXIT
   
   FileID = NewFileID
   EffDate = mskDate.Text
   iMode = S153_Ready
  
   Screen.MousePointer = vbDefault
   
   If Not DeleteFile_FromSever(FileID) Then GoTo BEFORE_EXIT
   
   cmdDownload.Visible = False: cmdDownload.enabled = False
   cmdDeleteFile.enabled = False
   
BEFORE_EXIT:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDownload_Click()
On Error GoTo ErrHandle
   
   Dim path As String
   
   
   
   filename = CONST_TMP_FILE_PDF
   path = CONST_TMP_PATH & "\"

   If filename = "" Then GoTo BEFORE_EXIT
   'path = Mid$(path, 1, InStrRev(path, "\"))
   If Not RecvInsureFile(FileID, path, filename) Then GoTo BEFORE_EXIT

   Call OnOpenFile(path & "\" & filename)


BEFORE_EXIT:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
  If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDownload_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

