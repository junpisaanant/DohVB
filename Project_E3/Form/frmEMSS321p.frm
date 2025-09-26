VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS321p 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "พิมพ์แผนบริการหล่อลื่น"
   ClientHeight    =   1725
   ClientLeft      =   4005
   ClientTop       =   4380
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1725
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Height          =   1485
      Left            =   60
      TabIndex        =   0
      Top             =   120
      Width           =   5655
      Begin VB.ComboBox cboRangeDate 
         Height          =   315
         ItemData        =   "frmEMSS321p.frx":0000
         Left            =   840
         List            =   "frmEMSS321p.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   630
         Width           =   975
      End
      Begin VB.ComboBox cboMonth 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1890
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   630
         Width           =   1395
      End
      Begin VB.ComboBox cboModelType 
         Height          =   315
         ItemData        =   "frmEMSS321p.frx":0004
         Left            =   2070
         List            =   "frmEMSS321p.frx":0011
         TabIndex        =   7
         Text            =   "ยานพาหนะ"
         Top             =   1020
         Visible         =   0   'False
         Width           =   2115
      End
      Begin VB.CommandButton cmdFrom 
         Caption         =   "..."
         Height          =   300
         Left            =   1500
         TabIndex        =   4
         Top             =   240
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   4320
         TabIndex        =   3
         Top             =   645
         Width           =   1100
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "ก่อนพิมพ์"
         Height          =   300
         Left            =   4320
         TabIndex        =   2
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   1875
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   2310
         _ExtentX        =   4075
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   3750
         TabIndex        =   11
         Top             =   630
         Width           =   435
         _ExtentX        =   767
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "2547"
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
         Left            =   840
         TabIndex        =   5
         Top             =   240
         Visible         =   0   'False
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   255
         Left            =   60
         TabIndex        =   13
         Top             =   690
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "พ.ศ."
         Height          =   255
         Left            =   3300
         TabIndex        =   12
         Top             =   630
         Width           =   375
      End
      Begin VB.Label lblModelType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   8
         Top             =   1080
         Visible         =   0   'False
         Width           =   1245
      End
      Begin VB.Label lblPlace 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่อง จักรกล"
         Height          =   525
         Left            =   15
         TabIndex        =   1
         Top             =   180
         Visible         =   0   'False
         Width           =   780
      End
   End
End
Attribute VB_Name = "frmEMSS321p"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "พิมพ์แผนบริการหล่อลื่น"
Private Const MODULE_NAME As String = "frmEMSS321p"
Private mLock As clsLockUI

Private mOrgID As String
Private mSpID As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String

Private mSelectPrint As Boolean
Private mDateRange As String
Private mYear As String
Private mMonth As String
Private mMp As Long

Private Const DATE_RANGE1 = "1 - 8"
Private Const DATE_RANGE2 = "9 - 16"
Private Const DATE_RANGE3 = "17 - 24"
Private Const DATE_RANGE4 = "25 - 31"

Public Property Get DateRange() As String
   DateRange = mDateRange
End Property
Public Property Get SelectPrint() As Boolean
   SelectPrint = mSelectPrint
End Property

Public Property Let Year_Month(pData As String)
   mMonth = Right$(pData, 2)
   mYear = Left$(pData, 4)
End Property


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   
   mSelectPrint = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFrom_Click()
On Error GoTo ErrHandle

   'frmEMSS_306.Show vbModal
   
   Call SelectOrg

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectOrg()
On Error GoTo ErrHandle

   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815
   
   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mOrgID = Frm.gOrg_ID
      mOrgCode = Frm.gOrg_Code
      mOrgSubCode = Frm.gORG_SUBCODE
      mOrgName = Frm.gOrg_Name
      mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
      txtOrgName.Text = mOrgName
   End If
   Unload Frm
   
   Me.enabled = True
   If mskOrgCode.enabled Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Sub






Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   

   mSelectPrint = True
   
   mDateRange = cboRangeDate.Text
   
   Me.Hide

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

Private Sub Form_Load()
On Error GoTo ErrHandle

   mMp = Screen.MousePointer

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me)
   Call CenterForm(Me)

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   
   Call InitUI
   
   Screen.MousePointer = vbDefault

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

Private Sub InitUI()
On Error GoTo ErrHandle

   mOrgID = gUser.ORG_ID
   mOrgCode = gUser.Org_Code
   mOrgSubCode = gUser.Org_SubCode
   mOrgName = gUser.ORG_NAME
      
   mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
   txtOrgName.Text = mOrgName
   
   Call AddItem
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitUI")
   err.Raise gErrhandler.LastErrNo, "InitUI", gErrhandler.LastErrMsg
End Sub

Private Sub AddItem()
On Error GoTo ErrHandle
   Dim i As Integer
   Dim strDate As String
   Dim lngMonth As Long
   
   '/* Month
   cboMonth.Clear
   For i = LBound(LongMonthTH()) To UBound(LongMonthTH())
      cboMonth.AddItem (LongMonthTH(i))
   Next i
   
   txtYear.Text = mYear
   cboMonth.listindex = CLng(mMonth) - 1
   
   '/* Date
   cboRangeDate.Clear
   Call cboRangeDate.AddItem(DATE_RANGE1, 0)
   Call cboRangeDate.AddItem(DATE_RANGE2, 1)
   Call cboRangeDate.AddItem(DATE_RANGE3, 2)
   Call cboRangeDate.AddItem(DATE_RANGE4, 3)
   cboRangeDate.listindex = 0
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   err.Raise gErrhandler.LastErrNo, "AddItem", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMp
   Set frmEMSS321p = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = vbKeyReturn Then
      If Not ValidateOrgCode Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
      
      Me.enabled = True
      If mskOrgCode.enabled Then
         Call SetHighLightMaskEdBox(mskOrgCode)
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

Private Function ValidateOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   ValidateOrgCode = False
   
   If mskOrgCode.Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode.Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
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

Private Function GetOrg() As Boolean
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
   
   strTemp = ReplaceMask(mskOrgCode.Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode.Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mOrgID = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtOrgName.Text = strData
   
   GetOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
