VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS382 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8895
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14625
   LinkTopic       =   "Form1"
   ScaleHeight     =   8895
   ScaleWidth      =   14625
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   360
      Left            =   10380
      TabIndex        =   11
      Top             =   6480
      Width           =   1155
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1545
      Left            =   60
      TabIndex        =   12
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10170
         TabIndex        =   7
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10170
         TabIndex        =   8
         Top             =   600
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1275
         Left            =   120
         TabIndex        =   13
         Top             =   180
         Width           =   10275
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   2955
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   540
            Width           =   300
         End
         Begin VB.CommandButton cmdPetrolGradeCode 
            Caption         =   "..."
            Height          =   300
            Left            =   3840
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   900
            Width           =   315
         End
         Begin VB.CheckBox chkFlagSubOrg 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมแขวง"
            Height          =   300
            Left            =   6180
            TabIndex        =   3
            Top             =   180
            Width           =   975
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2940
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   180
            Width           =   300
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   3300
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   180
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   0
            Left            =   2220
            TabIndex        =   0
            Top             =   180
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPetrolGradeCode 
            Height          =   315
            Left            =   2220
            TabIndex        =   4
            Top             =   900
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   80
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
         Begin EMS.SmartTextBox txtPetrolGradeDesc 
            Height          =   315
            Left            =   4200
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   900
            Width           =   4575
            _ExtentX        =   8070
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   3315
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   540
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   1
            Left            =   2235
            TabIndex        =   18
            Top             =   540
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   705
            TabIndex        =   19
            Top             =   570
            Width           =   1485
         End
         Begin VB.Label lblPetrolGradeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชนิดน้ำมัน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1425
            TabIndex        =   15
            Top             =   930
            Width           =   750
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   600
            TabIndex        =   14
            Top             =   210
            Width           =   1575
         End
      End
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   90
      TabIndex        =   10
      Top             =   6450
      Width           =   9285
      _ExtentX        =   16378
      _ExtentY        =   873
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4755
      Left            =   60
      TabIndex        =   9
      Top             =   1590
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   8387
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   8
      Column(1)       =   "frmEMSS382.frx":0000
      Column(2)       =   "frmEMSS382.frx":0128
      Column(3)       =   "frmEMSS382.frx":0260
      Column(4)       =   "frmEMSS382.frx":0394
      Column(5)       =   "frmEMSS382.frx":04D0
      Column(6)       =   "frmEMSS382.frx":0610
      Column(7)       =   "frmEMSS382.frx":074C
      Column(8)       =   "frmEMSS382.frx":0868
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS382.frx":099C
      FormatStyle(2)  =   "frmEMSS382.frx":0A7C
      FormatStyle(3)  =   "frmEMSS382.frx":0BD8
      FormatStyle(4)  =   "frmEMSS382.frx":0C88
      FormatStyle(5)  =   "frmEMSS382.frx":0D3C
      FormatStyle(6)  =   "frmEMSS382.frx":0E14
      ImageCount      =   0
      PrinterProperties=   "frmEMSS382.frx":0ECC
   End
End
Attribute VB_Name = "frmEMSS382"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 10
Private Const CONST_NO = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_SERVICE = 2
Private Const CONST_PETROL_GRADE_CODE = 3
Private Const CONST_REMAIN_QUANTITY = 4
Private Const CONST_UNIT_SHORT_NAME = 5
Private Const CONST_UNIT_PRICE = 6
Private Const CONST_TOTAL_PRICE = 7
Private Const CONST_SERVICE_TYPE = 8
Private Const CONST_DOH_CAR_NO = 9
Private Const CONST_A = "A"
Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private mOrgId As String
Private mSpID As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String
Private mModelType As String
Private mPetrolGradeCode As String
Private mOrgFrom As String
Private mOrgTo As String
Private Const MODULE_NAME = "frmEMSS382"
Private maFlagForJob() As String
Private mScreenNo As String
Dim mRowCount As Long
Private Const TITLE_NAME = "สืบค้นน้ำมันหล่อลื่นคงเหลือในหน่วยบริการหล่อลื่น / รถบริการหล่อลื่น"
Private mLock As clsLockUI
Private mCArray_EquipStatus As CGrdArray
Private Enum col
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
End Enum

Private Sub chkFlagSubOrg_Click()
 On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagSubOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mskOrgCode(0).Text = gConstOrgAddressFormat
   mskOrgCode(1).Text = gConstOrgAddressFormat
   Call ClearGrid
   ctlPrintFile.ClearField
   Me.Enabled = True
   txtPetrolGradeCode.Text = ""
   txtPetrolGradeCode.tag = ""
   txtPetrolGradeDesc.Text = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   ctlPrintFile.ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectOrg(index)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   Dim errcode As Long
'   Dim mClsReport As clsReport
'
'   Set mClsReport = New clsRptEMSF391
'
''#############  Load Form Preview ################
'   Load frmPreview
'   Set mClsReport.CGridArray = mCArray
'   Set mClsReport.VSPrinter = frmPreview.mSVSP
'
'   Call mClsReport.AddParam(mModelType, "MODEL_TYPE")
'   Call mClsReport.AddParam(mOrg, "ORG")
'   Call mClsReport.AddParam(mEqTypeFrom, "TYPE_CODE_FORM")
'   Call mClsReport.AddParam(mEqTypeTo, "TYPE_CODE_TO")
'
''############# Preview Report ################
'   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
''############# Show Report ################
'
'   Call Openform_Child(frmPreview, , True)
   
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

Private Sub cmdPetrolGradeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectPetrolGrade
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolGradeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strDesc As String
   Dim bSelect As String
   Dim strUnit As String

   SelectPetrolGrade = False

   frmEMSS_307.show vbModal
   bSelect = frmEMSS_307.Selected
   strCode = frmEMSS_307.PetrolGradeCode
   strDesc = frmEMSS_307.PetrolGradeDesc
   strID = frmEMSS_307.PetrolGradeID
   strUnit = frmEMSS_307.UnitShortName
   Unload frmEMSS_307
   
   If bSelect Then
      txtPetrolGradeCode.Text = strCode
      txtPetrolGradeCode.tag = strID
      txtPetrolGradeDesc.Text = strDesc
   End If
   
   SelectPetrolGrade = True

BEFORE_EXIT:
   
   Me.Enabled = True
   If txtPetrolGradeCode.Enabled Then
      txtPetrolGradeCode.SetFocus
   End If

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Sub txtPetrolGradeCode_Change()
On Error GoTo ErrHandle
   
   txtPetrolGradeDesc.Text = ""
   txtPetrolGradeCode.tag = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPetrolGradeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   mPetrolGradeCode = txtPetrolGradeCode.Text
   
   If Not GetPetrolGrade Then
'      Call ClearData
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPetrolGradeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function GetPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String


   GetPetrolGrade = False
   
   strServiceName = "E3_LstPetrolMap"
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", Trim(txtPetrolGradeCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   txtPetrolGradeCode.tag = SASDGetValue(gSASc, lngSout, "PG_ID")
   txtPetrolGradeCode.Text = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_CODE")
   txtPetrolGradeDesc.Text = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_DESC")
   
   GetPetrolGrade = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "ListPetrolGrade", gErrhandler.LastErrMsg
End Function
Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode(0).Text <> gConstOrgAddressFormat And Len(txtOrgName(0).Text) = 0 Then
      If Not GetOrg(0) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskOrgCode(1).Text <> gConstOrgAddressFormat And Len(txtOrgName(1).Text) = 0 Then
      If Not GetOrg(1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SrhPetrolRemain Then
      GoTo BEFORE_EXIT
   End If
   
   ctlPrintFile.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SrhPetrolRemain() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   Dim strLike As String
   Dim strT As String
   Dim strD As String
   Dim sEQ_STATUS As String
   Dim sFlag_Invert As String
   Dim sMskDate As String
   Dim sFLAGFORJOB As String
   SrhPetrolRemain = False
   strServiceName = "E3_SrhPetrolRemain"
   mCArray.Clear
   mCGridEx.Rebind
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_FR", Format_Org(mskOrgCode(0).Text, False)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_TO", SmartIIf(mskOrgCode(1).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(1).Text, False))) Then
      GoTo BEFORE_EXIT
   End If
   
   If txtPetrolGradeCode.tag <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", txtPetrolGradeCode.tag) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If chkFlagSubOrg.value = 0 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_ALL", "N") Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "FLAG_ALL", "Y") Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then GoTo BEFORE_EXIT

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_NO) = CStr(i + 1)
   aString(CONST_ORG_CODE) = SASDGetValue(gSASc, lngSout, "ORG_CODE")
   aString(CONST_SERVICE_TYPE) = SASDGetValue(gSASc, lngSout, "SERVICE_TYPE")
   aString(CONST_DOH_CAR_NO) = SASDGetValue(gSASc, lngSout, "DOH_CAR_NO")
   aString(CONST_PETROL_GRADE_CODE) = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_CODE")
   aString(CONST_REMAIN_QUANTITY) = SASDGetValue(gSASc, lngSout, "REMAIN_QUANTITY")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_UNIT_PRICE) = SASDGetValue(gSASc, lngSout, "UNIT_PRICE")
   aString(CONST_TOTAL_PRICE) = SASDGetValue(gSASc, lngSout, "TOTAL_PRICE")

   For i = 0 To lngRecordCount - 1
      ReDim pData(CONST_COL_COUNT - 1) As String
      pData(CONST_NO) = CStr(i + 1)
      pData(CONST_ORG_CODE) = GetParam(aString(CONST_ORG_CODE), aStart(CONST_ORG_CODE), aEof(CONST_ORG_CODE))
      pData(CONST_SERVICE_TYPE) = GetParam(aString(CONST_SERVICE_TYPE), aStart(CONST_SERVICE_TYPE), aEof(CONST_SERVICE_TYPE))
      pData(CONST_DOH_CAR_NO) = GetParam(aString(CONST_DOH_CAR_NO), aStart(CONST_DOH_CAR_NO), aEof(CONST_DOH_CAR_NO))
      pData(CONST_PETROL_GRADE_CODE) = GetParam(aString(CONST_PETROL_GRADE_CODE), aStart(CONST_PETROL_GRADE_CODE), aEof(CONST_PETROL_GRADE_CODE))
      pData(CONST_REMAIN_QUANTITY) = Format_Number(GetParam(aString(CONST_REMAIN_QUANTITY), aStart(CONST_REMAIN_QUANTITY), aEof(CONST_REMAIN_QUANTITY)), 1, True)
      pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
      pData(CONST_UNIT_PRICE) = GetParam(aString(CONST_UNIT_PRICE), aStart(CONST_UNIT_PRICE), aEof(CONST_UNIT_PRICE))
      pData(CONST_TOTAL_PRICE) = Format_Number(GetParam(aString(CONST_TOTAL_PRICE), aStart(CONST_TOTAL_PRICE), aEof(CONST_TOTAL_PRICE)), 2, True)
      
      If pData(CONST_SERVICE_TYPE) = CONST_A Then
         pData(CONST_SERVICE) = "บริการประจำหน่วย" & " " & pData(CONST_ORG_CODE)
      Else
         pData(CONST_SERVICE) = "รถบริการ" & " " & pData(CONST_DOH_CAR_NO)
      End If

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mPetrolGradeCode = txtPetrolGradeCode.Text & " " & txtPetrolGradeDesc.Text
   mOrgFrom = mskOrgCode(0).Text & " " & txtOrgName(0).Text
   mOrgTo = mskOrgCode(1).Text & " " & txtOrgName(1).Text
 
   mCGridEx.Rebind
   
   SrhPetrolRemain = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchEquipByRentOrg")
   err.Raise gErrhandler.LastErrNo, "SearchEquipByRentOrg", gErrhandler.LastErrMsg
End Function
   
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim IsFromSetFocus As Boolean
   ValidateData = False
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1)) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
      Else
         If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode(0, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode(1, False) Then
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateData")
   err.Raise gErrhandler.LastErrNo, "validateData", gErrhandler.LastErrMsg
End Function

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim separateChar As String
   Dim pCondition As String

   If mCArray.ItemCount = 0 Then
     
      mOrgFrom = mskOrgCode(0).Text & " " & txtOrgName(0).Text
      mOrgTo = mskOrgCode(1).Text & " " & txtOrgName(1).Text
   End If

   separateChar = ""

   If Trim$(mOrgFrom) <> gConstOrgAddressFormat Then
      pCondition = pCondition & separateChar & "ศูนย์เครื่องจักรกล " & mOrgFrom
      If Trim$(mOrgTo) <> gConstOrgAddressFormat Then
         pCondition = pCondition & separateChar & "ถึง ศูนย์เครื่องจักรกล " & mOrgTo
      End If
      separateChar = ", "
   End If
   
      If Len(mPetrolGradeCode) > 0 And Trim(mPetrolGradeCode) <> "" Then
      pCondition = pCondition & separateChar & "ชนิดน้ำมัน " & mPetrolGradeCode
      separateChar = ", "
   End If
   
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.fontSize = 12
   ctlPrintFile.MarginLeft = 700
   ctlPrintFile.MarginRight = 700
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = mScreenNo
   ctlPrintFile.PrintColumn = CONST_COL_COUNT

   ctlPrintFile.HeaderFormat = "^2|^4|^4|^3|^3|^3|^3|^4;"
   ctlPrintFile.DataFormat = "<2|^4|<4|<3|>3|<3|>3|>4;"
   Call ctlPrintFile.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Set mCArray = New CGrdArray
   Set mCGridEx = New CGridEX
   Set mCArray_EquipStatus = New CGrdArray
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me)
   Call InitGrid
   
   ctlPrintFile.Enabled = False
   ctlPrintFile.SCREEN_NO = mScreenNo
   
   mOrgId = gUser.ORG_ID
   mOrgCode = gUser.Org_Code
   mOrgSubCode = gUser.Org_SubCode
   mOrgName = gUser.ORG_NAME
   mskOrgCode(0).Text = mOrgCode & "-" & mOrgSubCode
   txtOrgName(0).Text = mOrgName
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยบริการหล่อลื่น", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_TYPE ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_CAR_NO ", 0, jgexAlignLeft, , , False)
   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   'grdData.ColumnAutoResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function GetOrg(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strTemp As String

   GetOrg = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   strTemp = ReplaceMask(mskOrgCode(index).Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode(index).Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "ศูนย์เครื่องจักรกล") Then
      GoTo BEFORE_EXIT
   End If
   
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mOrgId = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtOrgName(index).Text = strData
   
   GetOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function


Private Sub SelectOrg(index As Integer)
On Error GoTo ErrHandle

   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815
   
   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mOrgId = Frm.gOrg_ID
      mOrgCode = Frm.gOrg_Code
      mOrgSubCode = Frm.gORG_SUBCODE
      mOrgName = Frm.gOrg_Name
      mskOrgCode(index).Text = mOrgCode & "-" & mOrgSubCode
      txtOrgName(index).Text = mOrgName
   End If
   Unload Frm
      
   Me.Enabled = True
   If mskOrgCode(index).Enabled Then
      mskOrgCode(index).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Sub

Private Function ValidateOrgCode(index As Integer, ByVal isRequire As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   ValidateOrgCode = False
   
   If mskOrgCode(index).Text = gConstOrgAddressFormat Then
      If isRequire Then
         MsgBox GetMsg(Missing_Data, lblOrg(index).Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If mskOrgCode(index).Enabled Then
            mskOrgCode(index).SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         ValidateOrgCode = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   strOrg = ReplaceMask(mskOrgCode(index).Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, lblOrg(index)), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS382 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskOrgCode_Change(index As Integer)
On Error GoTo ErrHandle
   
   txtOrgName(index).Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = vbKeyReturn Then
      If Not ValidateOrgCode(index, True) Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrg(index) Then
         Me.Enabled = True
         If mskOrgCode(index).Enabled Then
            mskOrgCode(index).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         Call SetHighLightMaskEdBox(mskOrgCode(index))
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




