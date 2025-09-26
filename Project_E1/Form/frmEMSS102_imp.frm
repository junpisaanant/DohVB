VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS102_imp 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "เลือกประเภทไฟล์นำเข้า"
   ClientHeight    =   1860
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4515
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1860
   ScaleWidth      =   4515
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnCancel 
      Caption         =   "ยกเลิก"
      Height          =   360
      Left            =   2512
      TabIndex        =   3
      Top             =   1470
      Width           =   990
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "ตกลง"
      Height          =   360
      Left            =   1012
      TabIndex        =   2
      Top             =   1470
      Width           =   990
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   1395
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   4455
      Begin VB.OptionButton optImportDoh 
         BackColor       =   &H00E8EFE0&
         Caption         =   "นำเข้าข้อมูลเครื่องจักรกล"
         Height          =   405
         Left            =   480
         TabIndex        =   1
         Top             =   330
         Width           =   2025
      End
      Begin VB.OptionButton optImportReplDoh 
         BackColor       =   &H00E8EFE0&
         Caption         =   "นำเข้าข้อมูลเครื่องจักรกลทดแทน"
         Height          =   405
         Left            =   480
         TabIndex        =   4
         Top             =   690
         Width           =   2595
      End
      Begin VB.Label lblGetReplEquipTemplate 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(ไฟล์ตัวอย่าง)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3090
         TabIndex        =   6
         Top             =   780
         Width           =   930
      End
      Begin VB.Label lblGetEquipTemplate 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(ไฟล์ตัวอย่าง)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2550
         TabIndex        =   5
         Top             =   420
         Width           =   930
      End
   End
   Begin MSComDlg.CommonDialog comdlgSaveFile 
      Left            =   4020
      Top             =   1410
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS102_imp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME As String = "frmEMSS102_imp"
Private Const SCREEN_ID As String = "EMSS102_Imp"
Private Const TITLE_NAME As String = "เลือกประเภทการนำเข้าไฟล์"

Private Const SAMPLE_FILE As String = ""
Private Const SAMPLE_REPL_FILE As String = ""

Private mDialogResult As VbMsgBoxResult
Private mImportType As Integer

Public Property Get GET_DLG_RESULT() As VbMsgBoxResult
   GET_DLG_RESULT = mDialogResult
End Property

Public Property Get GET_IMPORT_TYPE() As Integer
   GET_IMPORT_TYPE = mImportType
End Property

Private Sub btnCancel_Click()
On Error GoTo ErrHandle

   mDialogResult = vbCancel

   Me.Hide
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "btnCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub btnOK_Click()
On Error GoTo ErrHandle

   If optImportDoh.value Then
      mImportType = 1
   ElseIf optImportReplDoh.value Then
      mImportType = 2
   End If
   
   mDialogResult = vbOK
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "btnOK_Click")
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
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   lblGetEquipTemplate.MousePointer = 99
   lblGetEquipTemplate.MouseIcon = LoadResPicture(102, vbResIcon)
   
   lblGetReplEquipTemplate.MousePointer = 99
   lblGetReplEquipTemplate.MouseIcon = LoadResPicture(102, vbResIcon)
         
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

Private Sub lblGetEquipTemplate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not GetFileTemplate(EquipTemplType.EQUIP) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "lblFileSampleImpDoh_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblGetReplEquipTemplate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not GetFileTemplate(EquipTemplType.REPL_EQUIP) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "lblFileSampleImpReplDoh_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetFileTemplate(pFileType As EquipTemplType) As Boolean
On Error GoTo ErrHandle

   Dim mSmtis As New clsSmtis
   Dim ErrMsg As String
   Dim pFileID As String, pFileName As String, strPath As String
   
   GetFileTemplate = False
   
   Select Case pFileType
      Case EquipTemplType.EQUIP
         pFileID = gTemplateFileIdEquip
         pFileName = "EquipTemplate.xls"
      Case EquipTemplType.REPL_EQUIP
         pFileID = gTemplateFileIdEquipRepl
         pFileName = "ReplaceEquipTemplate.xls"
      Case Else
         GoTo BEFORE_EXIT
   End Select
   
   If pFileID <> "" Then
      If mSmtis.Connect(frmGhost.SmarTISc1, gSmtisConnectType.Template) Then
         If mSmtis.RecvFile(frmGhost.SmarTISc1, CONST_TMP_PATH & "\", pFileName, pFileID) Then
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
         Else
            Call mSmtis.DisConnect(frmGhost.SmarTISc1)
            GoTo BEFORE_EXIT
         End If
      Else
         Call MsgBox("Connect Smtis Server Fail ", vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   comdlgSaveFile.CancelError = False
   comdlgSaveFile.Filter = "Excel 97-2003 Workbook (*.xls)|*.xls"
   comdlgSaveFile.DefaultExt = ".xls"
   
   Call comdlgSaveFile.ShowSave
   strPath = comdlgSaveFile.FileName
   If Len(Trim$(strPath)) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Call fileSystem.FileCopy(CONST_TMP_PATH & "\" & pFileName, strPath)
   Call OnOpenFile(strPath)
   
   GetFileTemplate = True

BEFORE_EXIT:
   Set mSmtis = Nothing
   Exit Function
ErrHandle:
   Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "GetFileSample")
   Err.Raise gErrhandler.LastErrNo, "GetFileSample", gErrhandler.LastErrMsg
End Function
