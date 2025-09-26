VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS303_r 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "บันทึกโอนสิทธิเรียกร้องในเงินภาษีหัก ณ ที่จ่าย [ACCS303_r]"
   ClientHeight    =   6285
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   9195
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7790
      TabIndex        =   11
      Top             =   5805
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   80
      TabIndex        =   6
      Top             =   5805
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   6360
      TabIndex        =   5
      Top             =   5805
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   7790
      TabIndex        =   4
      Top             =   5805
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   5685
      Left            =   80
      TabIndex        =   0
      Top             =   0
      Width           =   9045
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   2445
         Left            =   90
         TabIndex        =   1
         Top             =   3090
         Width           =   8790
         Begin VB.CheckBox chkRelease 
            BackColor       =   &H00FFFFFF&
            Caption         =   "มีการโอนสิทธิเรียกร้อง"
            Height          =   345
            Left            =   1905
            TabIndex        =   7
            Top             =   240
            Width           =   2265
         End
         Begin EMS.SmartTextBox txtReleaseTo 
            Height          =   1575
            Left            =   1905
            TabIndex        =   2
            Top             =   720
            Width           =   6735
            _extentx        =   11880
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            multiline       =   -1
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS303_r.frx":0000
            textfont        =   "frmACCS303_r.frx":002C
         End
         Begin VB.Label lblReturnReason 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "โอนสิทธิเรียกร้อง ในเงินดังกล่าวให้แก่"
            ForeColor       =   &H00000000&
            Height          =   390
            Left            =   240
            TabIndex        =   3
            Top             =   720
            Width           =   1560
            WordWrap        =   -1  'True
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2235
         Left            =   90
         TabIndex        =   8
         Top             =   720
         Width           =   8820
         _ExtentX        =   15558
         _ExtentY        =   3942
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStyle(1)  =   "frmACCS303_r.frx":0058
         FormatStyle(2)  =   "frmACCS303_r.frx":01B4
         FormatStyle(3)  =   "frmACCS303_r.frx":0264
         FormatStyle(4)  =   "frmACCS303_r.frx":0318
         FormatStyle(5)  =   "frmACCS303_r.frx":03F0
         FormatStyle(6)  =   "frmACCS303_r.frx":04A8
         FormatStyle(7)  =   "frmACCS303_r.frx":0588
         ImageCount      =   0
         PrinterProperties=   "frmACCS303_r.frx":05A8
      End
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   975
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   240
         Width           =   1905
         _extentx        =   3360
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   16777215
         disableforecolor=   0
         enabled         =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS303_r.frx":0780
         textfont        =   "frmACCS303_r.frx":07AC
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label lblReqNoFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ฎีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   300
         Width           =   645
      End
   End
End
Attribute VB_Name = "frmACCS303_r"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS303_r"
Private Const SCREEN_ID = "ACCS303_r"
Private Const TITLE_NAME = "บันทึกโอนสิทธิเรียกร้องในเงินภาษีหัก ณ ที่จ่าย"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As clsLockUI
Private m_CANCEL As Boolean
Private mReqId As String
Private mReqNo As String
'Private mReleaseTo As String
'Private mEnable As Boolean
Private iMode As Enum_ScrMode

Private Enum GCOL
   C_REQ_PER_ID
   C_SUPPLIER_NAME
   C_TAX_AMT
   C_RELEASE_TO
   C_RELEASE_FLAG
   C_COUNT
End Enum


Public Property Let P_REQ_ID(sVal As String)
   mReqId = sVal
End Property

Public Property Let P_REQ_NO(sVal As String)
   mReqNo = sVal
End Property

'Public Property Let P_RELEASE_TO(sVal As String)
'   mReleaseTo = sVal
'End Property
'
'Public Property Let P_ENABLE(sVal As Boolean)
'   mEnable = sVal
'End Property

Public Property Get P_CANCEL() As Boolean
   P_CANCEL = m_CANCEL
End Property

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_PER_ID", 1, jgexAlignLeft, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ถูกหักภาษี ณ ที่จ่าย", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โอนสิทธิเรียกร้องให้แก่", 13, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RELEASE_FLAG", 1, jgexAlignLeft, , , False)
   
   m_TotalWidth = 20
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim TabIndex As Integer
   TabIndex = 0

   Call SetSmartTextBoxProperty(txtReqNo, TabIndex, True)
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetCtrlProperty(chkRelease, TabIndex)
   Call SetSmartTextBoxProperty(txtReleaseTo, TabIndex, , , gMaxLengthRemark250)
    
'   txtReleaseTo.Enabled = mEnable
    
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         grdData.Enabled = False
         chkRelease.Enabled = False
         txtReleaseTo.Enabled = False
         
      Case Ready
         grdData.Enabled = True
         chkRelease.Enabled = False
         txtReleaseTo.Enabled = False
                 
      Case edit
         grdData.Enabled = True
         chkRelease.Enabled = True
         txtReleaseTo.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ByVal pShowDataNotFound As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim strTmp As String
     
   LoadData = False
   
   strServiceName = "A3_LstRequestRelease"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqId) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, pShowDataNotFound) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_REQ_PER_ID, "REQ_PER_ID")
      Call .SetValue(GCOL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call .SetValue(GCOL.C_TAX_AMT, "TAX_AMT")
      Call .SetValue(GCOL.C_RELEASE_TO, "RELEASE_TO")
      Call .SetValue(GCOL.C_RELEASE_FLAG, "RELEASE_FLAG")
      
      
      For i = 1 To lngRowCount
         strData(GCOL.C_REQ_PER_ID) = .GetValue(GCOL.C_REQ_PER_ID)
         strData(GCOL.C_SUPPLIER_NAME) = .GetValue(GCOL.C_SUPPLIER_NAME)
         strData(GCOL.C_TAX_AMT) = Format_Number(.GetValue(GCOL.C_TAX_AMT))
         strData(GCOL.C_RELEASE_TO) = .GetValue(GCOL.C_RELEASE_TO)
         strData(GCOL.C_RELEASE_FLAG) = .GetValue(GCOL.C_RELEASE_FLAG)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
  
   txtReqNo.Text = mReqNo
   
   m_CANCEL = True
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   Err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   
   If Trim$(txtReleaseTo.Text) = "" And chkRelease.value = CHK_TRUE Then
      MsgBox GetMsg(Missing_Data, lblReturnReason.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtReleaseTo.Visible And txtReleaseTo.Enabled Then
         txtReleaseTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim releaseFlag As String
   
   SaveData = False
   
   If chkRelease.value = CHK_TRUE Then
        releaseFlag = "Y"
   Else
        releaseFlag = "N"
   End If
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mReqId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_NO_TYPE", "R") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_PER_ID", mCArray(grdData.row, GCOL.C_REQ_PER_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RELEASE_FLAG", releaseFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RELEASE_TO", txtReleaseTo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
                  
   If Not modUtil.CallService(gSaSc, "A3_UpdRequestRefNo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Sub chkRelease_Click()
On Error GoTo ErrHandle

   Select Case chkRelease.value
      Case 0
         txtReleaseTo.Text = ""
         txtReleaseTo.Enabled = False
         
         lblReturnReason.ForeColor = &H0&
         
      Case 1
         txtReleaseTo.Enabled = True
         lblReturnReason.ForeColor = &HFF0000
         
        If grdData.row > 0 Then
            txtReleaseTo.Text = mCArray(grdData.row, GCOL.C_RELEASE_TO)
        End If
        
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkRelease_Click")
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
      If Not LoadData Then GoTo BEFORE_EXIT
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
    If Not SaveData Then
     GoTo BEFORE_EXIT
    End If
     
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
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

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call initGrid
   Call SetProperty
   Call InitData

   Call CenterForm(Me)
   
   iMode = Initial
   
    If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   
   mLock.UnlockUI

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

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
    
   Dim relFlag As String
   
   txtReleaseTo.Text = mCArray(grdData.row, GCOL.C_RELEASE_TO)
   relFlag = mCArray(grdData.row, GCOL.C_RELEASE_FLAG)
   
   Select Case relFlag
      Case "Y"
          chkRelease.value = CHK_TRUE
      Case Else
          chkRelease.value = CHK_FALSE
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
