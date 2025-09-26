VERSION 5.00
Begin VB.Form frmEMSS321a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "บริการครั้งก่อน/ต่อไป"
   ClientHeight    =   4920
   ClientLeft      =   2400
   ClientTop       =   2460
   ClientWidth     =   8160
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4920
   ScaleWidth      =   8160
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   6990
      TabIndex        =   1
      Top             =   4560
      Width           =   1125
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      Caption         =   "ค้นหา"
      Height          =   4425
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   8055
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   705
         Left            =   120
         TabIndex        =   20
         Top             =   270
         Width           =   7815
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   3780
            TabIndex        =   21
            Top             =   270
            Width           =   1635
            _ExtentX        =   2884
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
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtModelCode 
            Height          =   315
            Left            =   5940
            TabIndex        =   22
            Top             =   270
            Width           =   1635
            _ExtentX        =   2884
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
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtMachineNo 
            Height          =   315
            Left            =   1680
            TabIndex        =   29
            Top             =   270
            Width           =   1635
            _ExtentX        =   2884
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
            ForeColor       =   -2147483630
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
         Begin VB.Label lblP608ID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รุ่น"
            Height          =   255
            Left            =   5670
            TabIndex        =   23
            Top             =   270
            Width           =   255
         End
         Begin VB.Label lblMachineID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   24
            Top             =   270
            Width           =   1635
         End
         Begin VB.Label lblP104ID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            Height          =   255
            Left            =   3390
            TabIndex        =   26
            Top             =   270
            Width           =   375
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "กำหนดบริการครั้งต่อไป"
         Height          =   1245
         Left            =   120
         TabIndex        =   13
         Top             =   3060
         Width           =   7815
         Begin VB.CommandButton cmdNext 
            Caption         =   "เลือกกำหนดบริการครั้งต่อไป"
            Height          =   300
            Left            =   5310
            TabIndex        =   14
            Top             =   840
            Width           =   2295
         End
         Begin EMS.SmartTextBox txtNextMeterDefine 
            Height          =   315
            Left            =   2670
            TabIndex        =   16
            Top             =   300
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   1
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
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtNextServicCode 
            Height          =   315
            Left            =   2670
            TabIndex        =   27
            Top             =   690
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            Alignment       =   2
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
            ForeColor       =   -2147483630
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
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสบริการครั้งต่อไป"
            Height          =   255
            Left            =   120
            TabIndex        =   28
            Top             =   690
            Width           =   2505
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดเลขไมล์ที่ให้บริการครั้งต่อไป"
            Height          =   255
            Left            =   90
            TabIndex        =   18
            Top             =   300
            Width           =   2535
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ก.ม./ช.ม./วัน"
            Height          =   255
            Left            =   4350
            TabIndex        =   17
            Top             =   300
            Width           =   1035
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "การให้บริการครั้งสุดท้าย"
         Height          =   1935
         Left            =   120
         TabIndex        =   2
         Top             =   1050
         Width           =   7815
         Begin VB.ComboBox cboMeterDefine 
            Height          =   315
            Left            =   1140
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   300
            Width           =   1635
         End
         Begin VB.CommandButton cmdLast 
            Caption         =   "เลือกการให้บริการครั้งสุดท้าย"
            Height          =   300
            Left            =   5310
            TabIndex        =   15
            Top             =   1500
            Width           =   2295
         End
         Begin EMS.SmartTextBox txtMeterActualD 
            Height          =   315
            Left            =   5970
            TabIndex        =   3
            Top             =   300
            Width           =   1635
            _ExtentX        =   2884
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
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtMeterActualT 
            Height          =   315
            Left            =   3540
            TabIndex        =   4
            Top             =   300
            Width           =   1635
            _ExtentX        =   2884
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
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtServiceCode 
            Height          =   315
            Left            =   1140
            TabIndex        =   5
            Top             =   690
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            Alignment       =   2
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
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   6
            Top             =   690
            Width           =   1635
            _ExtentX        =   2884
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
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtOrg 
            Height          =   315
            Left            =   1140
            TabIndex        =   7
            Top             =   1080
            Width           =   6465
            _ExtentX        =   11404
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
            ForeColor       =   -2147483630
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "มิเตอร์"
            Height          =   255
            Left            =   5280
            TabIndex        =   25
            Top             =   330
            Width           =   645
         End
         Begin VB.Label lblP405ID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดบริการ"
            Height          =   255
            Left            =   60
            TabIndex        =   12
            Top             =   300
            Width           =   1035
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ทำจริง"
            Height          =   255
            Left            =   2940
            TabIndex        =   11
            Top             =   330
            Width           =   555
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสบริการ"
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   690
            Width           =   855
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Left            =   2790
            TabIndex        =   9
            Top             =   720
            Width           =   705
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ เครื่องจักรกล"
            Height          =   375
            Left            =   90
            TabIndex        =   8
            Top             =   990
            Width           =   1005
         End
      End
   End
End
Attribute VB_Name = "frmEMSS321a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type tService
   svMeterDefine As String
   svServiceCode As String
   svMeterActualT As String
   svMeterActualD As String
   svDocDate As String
   svServiceTableID As String
   svOrgCode As String
   svOrgName As String
End Type
Private maService() As tService

Private mPlanID As String
Private mServiceTableID As String
Private mYearMonth As String
Private mDohID As String
Private mDohNo As String
Private mMeterLastT As String
Private mMP As Long

Private Const TITLE_NAME As String = "บริการครั้งก่อน/ต่อไป"
Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS321a"

Private Sub cboMeterDefine_Click()
On Error GoTo ErrHandle
   
   Dim lngSelect As Long

   lngSelect = cboMeterDefine.listindex + 1

   txtMeterActualD.Text = maService(lngSelect).svMeterActualD
   txtMeterActualT.Text = maService(lngSelect).svMeterActualT
   txtServiceCode.Text = maService(lngSelect).svServiceCode
   txtDocDate.Text = maService(lngSelect).svDocDate
   txtOrg.Text = maService(lngSelect).svOrgCode & " " & maService(lngSelect).svOrgName
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMeterDefine_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLast_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox("ยืนยันการเลือกการให้บริการครั้งสุดท้าย", vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdatePlanByLastService(True) Then
      GoTo BEFORE_EXIT
   End If
   'frmEMSS321.RefreshPlanFlag = True
   Call frmEMSS321.RefreshPlan(False)
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLast_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdNext_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox("ยืนยันการเลือกกำหนดบริการครั้งต่อไป", vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not UpdatePlanByLastService(False) Then
      GoTo BEFORE_EXIT
   End If
   'frmEMSS321.RefreshPlanFlag = True
   Call frmEMSS321.RefreshPlan(False)
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNext_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Dim i As Long
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer

   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   
'   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
'      mskMachineNo.Mask = gConstMachineMask8
'   ElseIf gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
'      mskMachineNo.Mask = gConstMachineMask9
'   End If
   
'   mskMachineNo.Text = mDohNo
   
   txtMachineNo.Text = mDohNo
   cmdLast.enabled = False
   cmdNext.enabled = False

   If Not GetLastServiceTable Then
      GoTo BEFORE_EXIT
   End If
   If cboMeterDefine.ListCount > 0 Then
      cboMeterDefine.listindex = 0
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS321a = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetLastServiceTable() As Boolean
On Error GoTo ErrHandle

   GetLastServiceTable = False

   Dim i As Long
   Dim j As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim lngRecordCount As Long
   Dim strMeterLastT As String

   GetLastServiceTable = False
   
   strServiceName = "E3_GetLastServiceTable"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYearMonth) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "METER_LAST_T", mMeterLastT) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, , False) Then
      GoTo BEFORE_EXIT
   End If
   
   txtModelCode.Text = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   txtMakeCode.Text = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
   
   txtNextMeterDefine.Text = gSASc.SASDGetValue(lngSout, "NEXT_METER_DEFINE")
   txtNextServicCode.Text = gSASc.SASDGetValue(lngSout, "NEXT_SERVICE_CODE")
   If Len(txtNextServicCode.Text) = 0 Then
      cmdNext.enabled = False
   Else
      cmdNext.enabled = True
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   If lngRecordCount = 0 Then
      cmdLast.enabled = False
   Else
      cmdLast.enabled = True
   End If
   
   ReDim maService(lngRecordCount) As tService
   cboMeterDefine.Clear
   
   For i = 1 To lngRecordCount
   
      lngRow = i - 1
   
      maService(i).svMeterDefine = SASDGetValue_Array(gSASc, lngSout, "METER_DEFINE", lngRow)
      maService(i).svDocDate = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "DOC_DATE", lngRow), True)
      maService(i).svMeterActualD = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_D", lngRow)
      maService(i).svMeterActualT = SASDGetValue_Array(gSASc, lngSout, "METER_ACTUAL_T", lngRow)
      maService(i).svOrgCode = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OPERATE", lngRow)
      maService(i).svOrgName = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME", lngRow)
      maService(i).svServiceCode = SASDGetValue_Array(gSASc, lngSout, "SERVICE_CODE", lngRow)
      maService(i).svServiceTableID = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TABLE_ID", lngRow)
      
      cboMeterDefine.AddItem maService(i).svMeterDefine
      
   Next i

   GetLastServiceTable = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastServiceTable")
   err.Raise gErrhandler.LastErrNo, "GetLastServiceTable", gErrhandler.LastErrMsg
End Function

Private Function UpdatePlanByLastService(pLast As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceCode As String
   Dim strMeterDefine As String
   Dim strServiceTableID As String
   
   UpdatePlanByLastService = False
   
   strServiceName = "E3_UpdPlanByLastService"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
      GoTo BEFORE_EXIT
   End If
   If pLast Then
      strMeterDefine = cboMeterDefine.List(cboMeterDefine.listindex)
      strServiceCode = txtServiceCode.Text
      strServiceTableID = maService(cboMeterDefine.listindex + 1).svServiceTableID
   Else
      strMeterDefine = txtNextMeterDefine.Text
      strServiceCode = txtNextServicCode.Text
      strServiceTableID = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "METER_DEFINE", strMeterDefine) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_CODE", strServiceCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_TABLE_ID", strServiceTableID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PLAN_ID", mPlanID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePlanByLastService = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePlanByLastService")
   err.Raise gErrhandler.LastErrNo, "UpdatePlanByLastService", gErrhandler.LastErrMsg
End Function

Public Property Let DohID(pDohID As String)
   mDohID = pDohID
End Property

Public Property Let DohNo(pDohno As String)
   mDohNo = pDohno
End Property

Public Property Let YearMonth(pYearMonth As String)
   mYearMonth = pYearMonth
End Property

Public Property Let MeterLastT(pMeterLastT As String)
   mMeterLastT = pMeterLastT
End Property

Public Property Let PlanID(pPlanID As String)
   mPlanID = pPlanID
End Property

Public Property Let ServiceTableID(pServiceTableID As String)
   mServiceTableID = pServiceTableID
End Property
