VERSION 5.00
Object = "{8FF4C5A0-1A0C-11D4-9A1F-EF40A7BBFB28}#1.0#0"; "VSVPort7.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0357D97A-FA53-484E-8B28-3B1BDAD37129}#5.2#0"; "SMTISC5.ocx"
Begin VB.Form frmEMSS118 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6225
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7590
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   7590
   StartUpPosition =   1  'CenterOwner
   Begin SMTISC5.SmarTISc SmartTisC 
      Height          =   375
      Left            =   4920
      TabIndex        =   9
      Top             =   5760
      Visible         =   0   'False
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
   End
   Begin VSViewPort7LibCtl.VSViewPort VSVPort 
      Height          =   4770
      Left            =   90
      TabIndex        =   8
      Top             =   900
      Width           =   7395
      _cx             =   13044
      _cy             =   8414
      Appearance      =   0
      BorderStyle     =   1
      Enabled         =   -1  'True
      MousePointer    =   0
      BackColor       =   -2147483633
      AutoScroll      =   -1  'True
      VirtualWidth    =   1000
      VirtualHeight   =   1000
      LargeChangeHorz =   300
      LargeChangeVert =   300
      SmallChangeHorz =   30
      SmallChangeVert =   30
      Track           =   0   'False
      MouseScroll     =   -1  'True
      ProportionalBars=   -1  'True
      FocusTrack      =   0   'False
      FocusMarginLeft =   0
      FocusMarginTop  =   0
      Begin VB.Image imgPicture 
         Height          =   1095
         Left            =   0
         Top             =   0
         Width           =   1575
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   90
      TabIndex        =   7
      Top             =   5745
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1470
      TabIndex        =   6
      Top             =   5745
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2850
      TabIndex        =   5
      Top             =   5745
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เครื่องจักร"
      Height          =   765
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   7455
      Begin EMS.SmartTextBox txtCon_no 
         Height          =   315
         Left            =   1170
         TabIndex        =   2
         Top             =   270
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox MskDoh_no 
         Height          =   315
         Left            =   5250
         TabIndex        =   10
         Top             =   270
         Width           =   1875
         _ExtentX        =   3307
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
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่สัญญา"
         Height          =   195
         Left            =   330
         TabIndex        =   4
         Top             =   315
         Width           =   795
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขรหัสกรม"
         Height          =   195
         Left            =   3990
         TabIndex        =   3
         Top             =   315
         Width           =   1230
      End
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6210
      TabIndex        =   0
      Top             =   5760
      Width           =   1230
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   4275
      Top             =   5670
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS118"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS118"
Private Const SCREEN_ID = "EMSS118"
Private Const TITLE_NAME = "ข้อมูลภาพถ่ายเครื่องจักรกล"
Private Const FilterPic = "(*.jpg;*.gif)|*.jpg;*.gif"

Private mFileID As String
Private mFileType As String
Private mCon_no As String
Private mDOH_NO As String
Private mCon_id As String

Private BUDGET_EQUIP_TYPE As String
Private Const mConstMachineFormat13 = "__-_____-____-__"
Private Const mConstMachineFormat14 = "__-_____-____-__-_"
Private Const mConstMachineMask13 = "##-#####-####-##"
Private Const mConstMachineMask14 = "##-#####-####-##-#"
Dim mFromShow As Boolean
Dim mIMAGE_POSITION As String
Public Property Get gIMAGE_POSITION() As String
  gIMAGE_POSITION = mIMAGE_POSITION
End Property
Public Property Get gFileID() As String
  gFileID = mFileID
End Property

Public Property Get gFileType() As String
   gFileType = mFileType
End Property
Public Property Let gFromShow(pData As Boolean)
   mFromShow = pData
End Property
Public Property Let gIMAGE_POSITION(pData As String)
  mIMAGE_POSITION = pData
End Property
Public Property Let gCON_ID(pData As String)
   mCon_id = pData
End Property

Public Property Let gFileID(pData As String)
   mFileID = pData
End Property

Public Property Let gFileType(pData As String)
   mFileType = pData
End Property

Public Property Let gCON_NO(pData As String)
   mCon_no = pData
End Property

Public Property Let gDOH_NO(pData As String)
   mDOH_NO = pData
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPicture(True)
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, "ภาพถ่าย"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   mFileID = ""
   mFileType = ""
   mIMAGE_POSITION = ""
         
   imgPicture.Picture = VB.LoadPicture()
   Call ShowVSPort
   
   cmdAdd.Visible = True: cmdAdd.enabled = True
   cmdEdit.Visible = False: cmdEdit.enabled = True
   cmdDelete.Visible = False: cmdDelete.enabled = True
   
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

   Call ShowPicture(False)
   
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

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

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

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   
'   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
'      MskDoh_no.Mask = mConstMachineMask14
'   Else ' นอกเงินทุน
'      MskDoh_no.Mask = mConstMachineMask13
'   End If
'
   BUDGET_EQUIP_TYPE = gSelectBudget

   txtCon_no.Text = mCon_no
   MskDoh_no.Text = mDOH_NO
   
   If Not mFromShow Then
      If Trim$(mFileType) <> "" And Trim$(mFileID) <> "" Then
         cmdAdd.Visible = False: cmdAdd.enabled = False
         If Trim$(mIMAGE_POSITION) <> "" Then
            imgPicture.Picture = VB.LoadPicture(mIMAGE_POSITION)
            Call ShowVSPort
         Else
            If Not ShowImage_FromSever(Errcode) Then
               If Errcode = RET_DATA_NOT_FOUND Then
                  cmdAdd.Visible = True: cmdAdd.enabled = True
                  cmdEdit.Visible = False: cmdEdit.enabled = True
                  cmdDelete.Visible = False: cmdDelete.enabled = True
               Else
                  cmdEdit.Visible = True: cmdEdit.enabled = False
                  cmdDelete.Visible = True: cmdDelete.enabled = False
               End If
            Else
               cmdEdit.Visible = True: cmdEdit.enabled = True
               cmdDelete.Visible = True: cmdDelete.enabled = True
            End If
         End If
      Else
         cmdAdd.Visible = True: cmdAdd.enabled = True
         cmdEdit.Visible = False: cmdEdit.enabled = True
         cmdDelete.Visible = False: cmdDelete.enabled = True
      End If
   Else
      If Trim$(mFileType) <> "" And Trim$(mFileID) <> "" Then
         cmdAdd.Visible = False: cmdAdd.enabled = False
         If Not ShowImage_FromSever Then
            cmdEdit.Visible = False: cmdEdit.enabled = False
            cmdDelete.Visible = False: cmdDelete.enabled = False
         Else
            cmdEdit.Visible = False: cmdEdit.enabled = True
            cmdDelete.Visible = False: cmdDelete.enabled = True
         End If
      Else
         cmdAdd.Visible = False: cmdAdd.enabled = False
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
      End If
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPicture(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle

    Dim PictName As String
    
   Dim pPath As String
   Dim tmp() As String
   Dim i As Long
   Dim tmpFileType As String, tmpFileId As String
   pPath = gAppPathSmtis
   cmdDialog.FileName = ""
   cmdDialog.InitDir = pPath
   cmdDialog.DialogTitle = "ระบุภาพถ่าย"
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 2
   cmdDialog.ShowOpen
   If Trim$(cmdDialog.FileName) <> "" Then
      mIMAGE_POSITION = cmdDialog.FileName
      tmpFileType = LCase(Right$(mIMAGE_POSITION, 3))
      If Len(mIMAGE_POSITION) <> 0 Then
         If blnAdd Then
            If Not GetImageId(tmpFileId) Then GoTo BEFORE_EXIT
            mFileID = tmpFileId
            mFileType = tmpFileType
            cmdAdd.Visible = False: cmdAdd.enabled = False
            cmdEdit.Visible = True: cmdEdit.enabled = True
            cmdDelete.Visible = True: cmdDelete.enabled = True
         Else ' update
            If Trim$(mFileID) = "" Then
               If Not GetImageId(tmpFileId) Then GoTo BEFORE_EXIT
               mFileID = tmpFileId
            End If
            mFileType = tmpFileType
         End If
         imgPicture.Picture = VB.LoadPicture(mIMAGE_POSITION)
         Call ShowVSPort
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPicture")
   Err.Raise gErrhandler.LastErrNo, "ShowPicture", gErrhandler.LastErrMsg
End Sub

'Private Function AddImage_ToSever(ByVal sFileName As String, ByVal FileID As Long) As Boolean
'On Error GoTo ErrHandle
'Dim mSmtis As clsSmtis
'Set mSmtis = New clsSmtis
'
'AddImage_ToSever = False
'If Not mSmtis.Connect(SmartTisC) Then GoTo BEFORE_EXIT
'If Not mSmtis.SendFile(SmartTisC, sFileName, FileID) Then GoTo BEFORE_EXIT
'Call mSmtis.DisConnect(SmartTisC)
'
'AddImage_ToSever = True
'
'BEFORE_EXIT:
'   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
'   Exit Function
'ErrHandle:
'   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
'   Call gErrhandler.LogError(MODULE_NAME, "AddImage_ToSever")
'   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
'End Function

Private Function DeleteImage_FromSever() As Boolean
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Set mSmtis = New clsSmtis
Dim FileID As Long
DeleteImage_FromSever = False
If Trim$(mFileID) <> "" Then
   FileID = mFileID
   If Not mSmtis.Connect(SmartTisC, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
   If Not mSmtis.RemoveFile(SmartTisC, FileID) Then GoTo BEFORE_EXIT
   imgPicture.Picture = VB.LoadPicture()
   Call ShowVSPort
   Call mSmtis.DisConnect(SmartTisC)
End If
mFileID = ""
DeleteImage_FromSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DeleteImage_FromSever")
   Err.Raise gErrhandler.LastErrNo, "DeleteImage_FromSever", gErrhandler.LastErrMsg
End Function

Private Sub ShowVSPort()
On Error GoTo ErrHandle
   If imgPicture.Width > VSVPort.VirtualWidth Then
      VSVPort.VirtualWidth = imgPicture.Width
   End If
   If imgPicture.Height > VSVPort.VirtualHeight Then
      VSVPort.VirtualHeight = imgPicture.Height
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowVSPort")
   Err.Raise gErrhandler.LastErrNo, "ShowVSPort", gErrhandler.LastErrMsg
End Sub

Private Function ShowImage_FromSever(Optional Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Set mSmtis = New clsSmtis
Dim sPathFile As String, sFileName As String
Dim FileID As Long
ShowImage_FromSever = False
If Trim$(mFileType) <> "" And Trim$(mFileID) <> "" Then
   sPathFile = gAppPathSmtis
   sFileName = Trim$(mCon_id) & "." & mFileType
   FileID = mFileID
   If Not mSmtis.Connect(SmartTisC, gSmtisConnectType.EQUIP) Then GoTo BEFORE_EXIT
   If Not mSmtis.RecvFile(SmartTisC, sPathFile, sFileName, FileID) Then Errcode = RET_DATA_NOT_FOUND: GoTo BEFORE_EXIT
   imgPicture.Picture = VB.LoadPicture(sPathFile & sFileName)
   mIMAGE_POSITION = sPathFile & sFileName
   Call ShowVSPort
   Call mSmtis.DisConnect(SmartTisC)
End If

ShowImage_FromSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowImage_FromSever")
   Err.Raise gErrhandler.LastErrNo, "ShowImage_FromSever", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS118 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetImageId(ByRef mFileID As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sDoh_No As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
   GetImageId = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   mServiceName = "EMS_GetImageId"
   
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
 
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
      sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Invalid_Data, , sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   pData(0) = SASDGetValue(gSaSc, rcode, "IMAGE_ID")
   
   mFileID = Trim$(pData(0))
   
   GetImageId = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetImageId")
   Err.Raise gErrhandler.LastErrNo, "GetImageId", gErrhandler.LastErrMsg
End Function

'Private Function Update_ToDB(ByVal mCON_ID As String, ByVal mFileID As String, ByVal mFileType As String) As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim sData As String
'Dim pData(2) As String
'Dim sDoh_No As String
'Dim sYear As String
'Dim sMsgThai As String
'Dim mServiceName As String
'Update_ToDB = False
'
'pSASD = gSASc.SASDAlloc
'If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "JN2_ID", mCON_ID) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "IMAGE_ID", mFileID) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "IMAGE_TYPE", mFileType) Then GoTo BEFORE_EXIT
'' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'
'mServiceName = "E8_UpdJN2ImageId"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
'
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_EDIT_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(0, "ไม่สามารถแก้ไขข้อมูลรูปถ่ายได้", sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
'
'Update_ToDB = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
'   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
'End Function

