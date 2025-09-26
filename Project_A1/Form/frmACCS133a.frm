VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS133a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เพิ่มรายละเอียดค่าใช้จ่าย แต่ละหน่วยงาน"
   ClientHeight    =   5100
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7050
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5100
   ScaleWidth      =   7050
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   3975
      Left            =   60
      TabIndex        =   1
      Top             =   570
      Width           =   6885
      Begin EMS.ComboSelect cboExpenseName 
         Height          =   315
         Left            =   1530
         TabIndex        =   16
         Top             =   3120
         Width           =   2355
         _extentx        =   4154
         _extenty        =   556
         font            =   "frmACCS133a.frx":0000
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่มรายการ"
         Height          =   285
         Left            =   2520
         TabIndex        =   9
         Top             =   3540
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2715
         Left            =   210
         TabIndex        =   7
         Top             =   300
         Width           =   6465
         _ExtentX        =   11404
         _ExtentY        =   4789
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
         FormatStyle(1)  =   "frmACCS133a.frx":002C
         FormatStyle(2)  =   "frmACCS133a.frx":0188
         FormatStyle(3)  =   "frmACCS133a.frx":0238
         FormatStyle(4)  =   "frmACCS133a.frx":02EC
         FormatStyle(5)  =   "frmACCS133a.frx":03C4
         FormatStyle(6)  =   "frmACCS133a.frx":047C
         FormatStyle(7)  =   "frmACCS133a.frx":055C
         ImageCount      =   0
         PrinterProperties=   "frmACCS133a.frx":057C
      End
      Begin EMS.SmartTextBox txtAmount 
         Height          =   315
         Left            =   4800
         TabIndex        =   8
         Top             =   3120
         Width           =   1875
         _extentx        =   3307
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   2
         maxlength       =   20
         maxvalue        =   9999999999999.99
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS133a.frx":0754
         textfont        =   "frmACCS133a.frx":0780
         alignment       =   1
         alignment       =   1
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิกรายการ"
         Height          =   285
         Left            =   5340
         TabIndex        =   13
         Top             =   3540
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึกรายการ"
         Height          =   285
         Left            =   3930
         TabIndex        =   12
         Top             =   3540
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไขรายการ"
         Height          =   285
         Left            =   3930
         TabIndex        =   10
         Top             =   3540
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบรายการ"
         Height          =   285
         Left            =   5340
         TabIndex        =   11
         Top             =   3540
         Width           =   1335
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3960
         TabIndex        =   3
         Top             =   3180
         Width           =   765
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายการค่าใช้จ่าย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   285
         TabIndex        =   2
         Top             =   3180
         Width           =   1185
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   345
      Left            =   60
      TabIndex        =   14
      Top             =   4620
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   345
      Left            =   5640
      TabIndex        =   15
      Top             =   4620
      Width           =   1335
   End
   Begin VB.CommandButton cmdFind 
      Caption         =   "..."
      Height          =   315
      Left            =   1860
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   150
      Width           =   375
   End
   Begin MSMask.MaskEdBox mskOrgCode 
      Height          =   315
      Left            =   900
      TabIndex        =   4
      Top             =   150
      Width           =   885
      _ExtentX        =   1561
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   6
      Mask            =   "###-##"
      PromptChar      =   "_"
   End
   Begin EMS.SmartTextBox txtOrgName 
      Height          =   315
      Left            =   2280
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   150
      Width           =   4665
      _extentx        =   8229
      _extenty        =   556
      borderstyle     =   0
      bordercolor     =   0
      disableforecolor=   0
      enabled         =   0
      maxlength       =   0
      maxvalue        =   0
      scrollbars      =   0
      tabonenter      =   0
      text            =   ""
      id              =   ""
      fixlength       =   0
      textfont        =   "frmACCS133a.frx":07AC
      textfont        =   "frmACCS133a.frx":07D8
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "หน่วยงาน"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   120
      TabIndex        =   0
      Top             =   210
      Width           =   690
   End
End
Attribute VB_Name = "frmACCS133a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS133a"
Private Const SCREEN_ID = "ACCS133a"
'Private Const TITLE_NAME = "ข้อมูล รายการ โอนขายบิล ตามหน่วยงาน"
Private TITLE_NAME As String

Private mCLocalGridArray As CgrdArray
Private mCGridEX As CGridEX
Private mCExpCbo As clsExpense

Private MainMode As Enum_ScrMode
Private mCOrg As clsOrg

Private mBudgetYear As String
Private mSendNo As String
Private mOrgID As String
Private mOrgCode As String
Private mOrgName As String
Private mPageCode As String
Private mParentFrm As Form

Private mPageMode As String    'true = add, false = edit

Private Enum EXP_DATA
   E_EXP_CODE = 0
   E_EXP_NAME
   E_EXP_AMT
   E_COUNT
End Enum

'##################################################################
'#                                                                #
'#                        PROPERTIES ZONE                         #
'#                                                                #
'##################################################################

Public Property Let P_ORG_ID(ORG_ID As String)
   mOrgID = ORG_ID
End Property

Public Property Let P_ORG_CODE(Org_code As String)
   mOrgCode = Org_code
End Property

Public Property Let P_ORG_NAME(Org_name As String)
   mOrgName = Org_name
End Property

Public Property Let P_BUDGET_YEAR(BUDGET_YEAR As String)
   mBudgetYear = BUDGET_YEAR
End Property

Public Property Let P_SEND_NO(SEND_NO As String)
   mSendNo = SEND_NO
End Property

Public Property Let P_FROM_PAGE(PageCode As String)
   mPageCode = PageCode
End Property

Public Property Let P_PAGE_MODE(sPageMode As String)
   mPageMode = sPageMode
End Property

Public Property Get P_ORG_ID() As String
   P_ORG_ID = mOrgID
End Property

Public Property Let P_TITLE_NAME(sTitleName As String)
   TITLE_NAME = sTitleName
End Property

Public Property Let SET_PARENT_FORM(ByRef pFrm As Form)
   Set mParentFrm = pFrm
End Property


'##################################################################
'#                                                                #
'#                         FUNCTION ZONE                          #
'#                                                                #
'##################################################################

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Dim i As String

Set mCGridEX = New CGridEX
Set mCLocalGridArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CODE", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)

   m_TotalWidth = 8
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCLocalGridArray.Init(EXP_DATA.E_COUNT)
   Call mCGridEX.InitObject(grdData, mCLocalGridArray, , False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetCtrlProperty(cboExpenseName, TabIndex)
   Call SetSmartTextBoxProperty(txtAmount, TabIndex, , eCurrency)
   Call SetCtrlProperty(cmdAdd, TabIndex)
   
   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdDelete, TabIndex)
   
   Call SetCtrlProperty(cmdOK, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   If txtOrgName.text <> "" Then
      If cboExpenseName.ListCount > 0 Then
         cboExpenseName.listindex = 0
      Else
         cboExpenseName.listindex = -1
      End If
      txtAmount.text = 0#
   Else
      cboExpenseName.listindex = -1
      txtAmount.text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case initial
         grdData.Enabled = False
         cboExpenseName.Enabled = False
         txtAmount.Enabled = False
      Case Ready
         grdData.Enabled = True
         cboExpenseName.Enabled = True
         txtAmount.Enabled = True
      Case Add
         grdData.Enabled = False
         cboExpenseName.Enabled = True
         txtAmount.Enabled = True
      Case edit
         grdData.Enabled = False
         cboExpenseName.Enabled = True
         txtAmount.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If cboExpenseName.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการค่าใช้จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboExpenseName.Visible = True And cboExpenseName.Enabled = True Then
         cboExpenseName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Val(UnFormat_Number(txtAmount.text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAmount.Visible = True And txtAmount.Enabled = True Then
         txtAmount.SetFocus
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

Private Sub cboExpenseName_Change()
On Error GoTo ErrHandle
Dim ItemIndex As Integer

   If MainMode = Ready Then
      'Do Nothing
   ElseIf MainMode = Add Then
      txtAmount.text = "0.00"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExpenseName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExpenseName_Click()
On Error GoTo ErrHandle
Dim ItemIndex As Integer

   If MainMode = Ready Then
      'Do Nothing
   ElseIf MainMode = Add Then
      txtAmount.text = "0.00"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExpenseName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                        BUTTON EVENT ZONE                       #
'#                                                                #
'##################################################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearField
   
   MainMode = Add
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   Call cboExpenseName.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
Dim GridRowIndex As Integer
Dim cboListIndex As Integer
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   cboListIndex = cboExpenseName.value
   GridRowIndex = grdData.row
   
   If Not ChkDupGridData(mCLocalGridArray, Trim$(cboExpenseName.text), CLng(GridRowIndex), EXP_DATA.E_EXP_NAME, " รายการค่าใช้จ่าย ") Then
      GoTo BEFORE_EXIT
   End If
   
   mCLocalGridArray(GridRowIndex, EXP_DATA.E_EXP_CODE) = mCExpCbo.EXP_CODE(cboListIndex)
   mCLocalGridArray(GridRowIndex, EXP_DATA.E_EXP_NAME) = Trim$(cboExpenseName.text)
   mCLocalGridArray(GridRowIndex, EXP_DATA.E_EXP_AMT) = Format_Number(Trim$(txtAmount.text))
   
   mCGridEX.Rebind
   
   grdData.row = GridRowIndex
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim GridRowIndex As Integer

   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการค่าใช้จ่าย "), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   GridRowIndex = grdData.row
   Call mCLocalGridArray.Remove(GridRowIndex)

   mCGridEX.Rebind
   
   If mCLocalGridArray.ItemCount > 0 Then
      grdData.row = 1
      Call FillData
   Else
      MainMode = initial
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
   
      Call ClearField
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Unload Me

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCOrg = New clsOrg

   '---------- GET DATA FROM MAIN FORM ----------
   
   Select Case mPageCode
      Case gCase_CENTER_BUDGET
         If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, ONLY_CENTER_ORG) Then GoTo BEFORE_EXIT
         If mParentFrm Is Nothing Then
            If Not frmACCS131.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then GoTo BEFORE_EXIT
         Else
            If Not mParentFrm.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then GoTo BEFORE_EXIT
         End If
         
      Case gCase_BRANCH_BUDGET
         If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, ONLY_NOT_CENTER_ORG) Then GoTo BEFORE_EXIT
         If mParentFrm Is Nothing Then
            If Not frmACCS133.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then GoTo BEFORE_EXIT
         Else
            If Not mParentFrm.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then GoTo BEFORE_EXIT
         End If
         
         
   End Select
   
   mCGridEX.Rebind
   '---------------------------------------------

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateAllData() As Boolean
On Error GoTo ErrHandle

   ValidateAllData = False
   
   If mskOrgCode <> gConstOrgAddressFormat Then
      Select Case mPageCode
         Case gCase_CENTER_BUDGET
            If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_CENTER_ORG) Then GoTo BEFORE_EXIT
         Case gCase_BRANCH_BUDGET
            If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_NOT_CENTER_ORG) Then GoTo BEFORE_EXIT
      End Select
      
      txtOrgName.text = mCOrg.Org_name
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, " รหัสหน่วยงาน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData.Visible = True And grdData.Enabled = True Then
         grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, " ค่าใช้จ่าย ของหน่วยงาน" & txtOrgName.text), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData.Visible = True And grdData.Enabled = True Then
         grdData.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateAllData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAllData")
   Err.Raise gErrhandler.LastErrNo, "ValidateAllData", gErrhandler.LastErrMsg
End Function

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateAllData Then GoTo BEFORE_EXIT
   
   Select Case mPageCode
      Case gCase_CENTER_BUDGET
         If mParentFrm Is Nothing Then
            If Not frmACCS131.Rx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray, _
                                             mCOrg.ORG_FULLCODE, _
                                             mCOrg.Org_name) Then _
               GoTo BEFORE_EXIT
         Else
            If Not mParentFrm.Rx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray, _
                                                mCOrg.ORG_FULLCODE, _
                                                mCOrg.Org_name) Then _
                  GoTo BEFORE_EXIT
         End If
      Case gCase_BRANCH_BUDGET
         If mParentFrm Is Nothing Then
            If Not frmACCS133.Rx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray, _
                                             mCOrg.ORG_FULLCODE, _
                                             mCOrg.Org_name) Then _
               GoTo BEFORE_EXIT
         Else
            If Not mParentFrm.Rx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray, _
                                                mCOrg.ORG_FULLCODE, _
                                                mCOrg.Org_name) Then _
                  GoTo BEFORE_EXIT
         End If
   End Select
   
   If grdData.ItemCount > 0 Then
      grdData.row = 1
      Call FillData
   End If
   
   MainMode = Ready
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim pData() As String
Dim i As Integer

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   ReDim pData(0 To 2) As String
   
   pData(EXP_DATA.E_EXP_CODE) = mCExpCbo.EXP_CODE(cboExpenseName.listindex)
   If Not ChkDupGridData(mCLocalGridArray, pData(EXP_DATA.E_EXP_CODE), grdData.ItemCount + 1, EXP_DATA.E_EXP_CODE, "รายการค่าใช้จ่าย") Then GoTo BEFORE_EXIT
   
   pData(EXP_DATA.E_EXP_NAME) = cboExpenseName.text
   pData(EXP_DATA.E_EXP_AMT) = Format_Number(Trim$(txtAmount.text))
   
   mCLocalGridArray.Add pData
   mCGridEX.Rebind
   
   grdData.row = grdData.ItemCount

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearField

   If grdData.ItemCount > 0 And MainMode = Add Then
      MainMode = Ready
   Else
      MainMode = initial
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   grdData.row = 1
   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       CONTROL EVEN ZONE                        #
'#                                                                #
'##################################################################

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI

   Set mCExpCbo = New clsExpense
   Set mCOrg = New clsOrg
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   Call initGrid
   
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
    Select Case mPageCode
      Case gCase_CENTER_BUDGET
         If Not mCExpCbo.Init("", IIf(mBudgetYear <> "", mBudgetYear, gUser.Default_Budget_Year)) Then GoTo BEFORE_EXIT
      Case gCase_BRANCH_BUDGET
         If Not mCExpCbo.Init("", IIf(mBudgetYear <> "", mBudgetYear, gUser.Default_Budget_Year), , "Y") Then GoTo BEFORE_EXIT
   End Select
   If Not mCExpCbo.LoadData_CboExpenseName(cboExpenseName, False) Then GoTo BEFORE_EXIT
   Call ClearField
   
   mCLocalGridArray.Clear
   '---------- GET DATA FROM MAIN FORM ----------
   
   If mOrgID <> "" Then
      mskOrgCode.text = mOrgCode
      
      Select Case mPageCode
      
         Case gCase_CENTER_BUDGET
            If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_CENTER_ORG) Then GoTo BEFORE_EXIT
            If mParentFrm Is Nothing Then
               If Not frmACCS131.Tx_GRID_DATA(mOrgID, mCLocalGridArray) Then GoTo BEFORE_EXIT
            Else
               If Not mParentFrm.Tx_GRID_DATA(mOrgID, mCLocalGridArray) Then GoTo BEFORE_EXIT
            End If
            
         Case gCase_BRANCH_BUDGET
            If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_NOT_CENTER_ORG) Then GoTo BEFORE_EXIT
            If mParentFrm Is Nothing Then
               If Not frmACCS133.Tx_GRID_DATA(mOrgID, mCLocalGridArray) Then GoTo BEFORE_EXIT
            Else
               If Not mParentFrm.Tx_GRID_DATA(mOrgID, mCLocalGridArray) Then GoTo BEFORE_EXIT
            End If

      End Select

   End If
   
   mCGridEX.Rebind

   '---------------------------------------------
      
   txtOrgName.text = mCOrg.Org_name
   
   If grdData.ItemCount > 0 Then
      MainMode = Ready
   Else
      MainMode = initial
   End If
   
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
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

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If mCLocalGridArray(grdData.row, EXP_DATA.E_EXP_NAME) = "" Then GoTo BEFORE_EXIT

   Call FillData

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCLocalGridArray.ItemCount > 0 Then
      mCLocalGridArray.Clear
      mCGridEX.Rebind
   End If
   
   cboExpenseName.listindex = -1
   txtAmount.text = ""
   txtOrgName.text = ""
   
   MainMode = initial
   
   Call ClearField
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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

Private Sub FillData()
On Error GoTo ErrHandle
Dim sEXPNAME As String

   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   
   
   sEXPNAME = mCLocalGridArray(grdData.row, EXP_DATA.E_EXP_NAME)
   If sEXPNAME = "" Then
      cboExpenseName.listindex = -1
   Else
      cboExpenseName.text = sEXPNAME
   End If
   
   txtAmount.text = mCLocalGridArray(grdData.row, EXP_DATA.E_EXP_AMT)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

'####################################################################
'#################### MSKEDBOX AND TEXTBOX EVNET ####################
'####################################################################

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   mCLocalGridArray.Clear
   Set mCOrg = New clsOrg

   Select Case mPageCode
      Case gCase_CENTER_BUDGET
         If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_CENTER_ORG) Then _
            mskOrgCode.text = gConstOrgAddressFormat: GoTo BEFORE_EXIT
            
         If mParentFrm Is Nothing Then
            If Not frmACCS131.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then MainMode = initial
         Else
            If Not mParentFrm.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then MainMode = initial
         End If
         
      Case gCase_BRANCH_BUDGET
         If Not GetOrg_Acc(mCOrg, mskOrgCode, ONLY_NOT_CENTER_ORG) Then _
            mskOrgCode.text = gConstOrgAddressFormat: GoTo BEFORE_EXIT
         If mParentFrm Is Nothing Then
            If Not frmACCS133.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then MainMode = initial
         Else
            If Not mParentFrm.Tx_GRID_DATA(mCOrg.ORG_ID, mCLocalGridArray) Then MainMode = initial
         End If
   End Select
   
   Call FillData
   
   mskOrgCode.tag = mCOrg.ORG_ID
   mskOrgCode.text = mCOrg.ORG_FULLCODE
   txtOrgName.text = mCOrg.Org_name
   
   Call ClearField
   
   mCGridEX.Rebind
      
   If grdData.ItemCount > 0 Then
      MainMode = Ready
   Else
      MainMode = initial
   End If
   
   FillData
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmount_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAmount)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
