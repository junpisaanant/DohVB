VERSION 5.00
Begin VB.UserControl ACCU214 
   BackStyle       =   0  'Transparent
   ClientHeight    =   7305
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12615
   ScaleHeight     =   7305
   ScaleWidth      =   12615
   Begin EMS.ACCU214_6 accu214_6 
      Height          =   1965
      Left            =   9720
      TabIndex        =   5
      Top             =   4770
      Width           =   1455
      _extentx        =   2566
      _extenty        =   3466
   End
   Begin EMS.ACCU214_5 accu214_5 
      Height          =   2175
      Left            =   7590
      TabIndex        =   4
      Top             =   4710
      Width           =   1965
      _extentx        =   3466
      _extenty        =   3836
   End
   Begin EMS.ACCU214_4 accu214_4 
      Height          =   2145
      Left            =   5580
      TabIndex        =   3
      Top             =   4800
      Width           =   1815
      _extentx        =   3201
      _extenty        =   3784
   End
   Begin EMS.ACCU214_3 accu214_3 
      Height          =   2175
      Left            =   3660
      TabIndex        =   2
      Top             =   4740
      Width           =   1905
      _extentx        =   3360
      _extenty        =   3836
   End
   Begin EMS.ACCU214_2 accu214_2 
      Height          =   2355
      Left            =   1800
      TabIndex        =   0
      Top             =   4770
      Width           =   1845
      _extentx        =   3254
      _extenty        =   4154
   End
   Begin EMS.ACCU214_1 accu214_1 
      Height          =   3525
      Left            =   180
      TabIndex        =   1
      Top             =   420
      Width           =   11685
      _ExtentX        =   20611
      _ExtentY        =   6218
   End
End
Attribute VB_Name = "ACCU214"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME  As String = "ACCU214_1"
Private Const SCREEN_ID  As String = "ACCU214_1"
Private Const TITLE_NAME  As String = "ACCU214_1"
Private iMode As Enum_ScrMode

Private mDocType As String
Private mRbWDId As String
Private mInvID As String
Private mInvNo As String
Private mRCode As Long
Private mBudgetYear As String
Private mTransDate As String

Private mRecName As String
Private mRecPos As String
Private mSignatoryName As String
Private mSignatoryPos1 As String
Private mSignatoryPos2 As String
Private mSignatoryPos3 As String
Private mWarnDocNo As String
Private mWarnDocID As String

Event InvlidPrecondition(ControlName As String)

Public Property Let rcode(lVal As Long)
   mRCode = lVal
   Select Case mDocType
      Case "1":
          accu214_1.rcode = mRCode
      Case "2":
          accu214_2.rcode = mRCode
      Case "3":
          accu214_3.rcode = mRCode
      Case "4":
          accu214_4.rcode = mRCode
      Case "5":
          accu214_5.rcode = mRCode
      Case "6":
          accu214_6.rcode = mRCode
      Case Else:
          accu214_1.rcode = mRCode
          accu214_2.rcode = mRCode
          accu214_3.rcode = mRCode
          accu214_4.rcode = mRCode
          accu214_5.rcode = mRCode
          accu214_6.rcode = mRCode
   End Select
End Property

Public Property Get refDocType() As String
   If mDocType = "1" Then refDocType = accu214_1.refDocType
End Property

Public Property Get RbWdId() As String
   If mDocType = "1" Then RbWdId = accu214_1.RbWdId
End Property

Public Property Get P126Id() As String
   If mDocType = "2" Then P126Id = accu214_2.P126Id
End Property

Public Property Get PartP126Id() As String
   If mDocType = "2" Then PartP126Id = accu214_2.PartP126Id
End Property

Public Property Get CrtBailId() As String
   If mDocType = "3" Then CrtBailId = accu214_3.CrtBailId
End Property

Public Property Get EmpBailId() As String
   If mDocType = "4" Then EmpBailId = accu214_4.EmpBailId
End Property

Public Property Get BookBankId() As String
   If mDocType = "6" Then BookBankId = accu214_6.BookBankId
End Property

Public Property Get refDocNo() As String
   Select Case mDocType
      Case "1":
          refDocNo = accu214_1.refDocNo
      Case "2":
          refDocNo = accu214_2.refDocNo
      Case "3":
          refDocNo = accu214_3.refDocNo
      Case "4":
          refDocNo = accu214_4.refDocNo
      Case "5":
          refDocNo = accu214_5.refDocNo
      Case "6":
          refDocNo = accu214_6.refDocNo
   End Select
End Property

Public Property Get RefDocDate() As String
   Select Case mDocType
      Case "1":
          RefDocDate = accu214_1.RefDocDate
      Case "2":
          RefDocDate = accu214_2.RefDocDate
      Case "3":
          RefDocDate = accu214_3.RefDocDate
      Case "4":
          RefDocDate = accu214_4.RefDocDate
      Case "5":
          RefDocDate = accu214_5.RefDocDate
      Case "6":
          RefDocDate = accu214_6.RefDocDate
   End Select
End Property

Public Property Get SendTreasuryId() As String
   If mDocType = "5" Then SendTreasuryId = accu214_5.SendTreasuryId
End Property

Public Property Set ClsLockUI(val As ClsLockUI)
   Set mLock = val
End Property

Public Property Let budgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Let DocType(val As String)
   mDocType = val
End Property

Public Property Get InvNo() As String
   InvNo = mInvNo
End Property

Public Property Get wdAmt() As String
  
   Select Case mDocType
      Case "1":
          wdAmt = accu214_1.wdAmt
      Case "2":
          wdAmt = accu214_2.wdAmt
      Case "3":
          wdAmt = accu214_3.wdAmt
      Case "4":
          wdAmt = accu214_4.wdAmt
      Case "5":
          wdAmt = accu214_5.wdAmt
      Case "6":
          wdAmt = accu214_6.wdAmt
   End Select

End Property

Public Property Let revenueTypeId(val As String)

   Select Case mDocType
      Case "1":
         accu214_1.revenueTypeId = val
      Case "2":
         accu214_2.revenueTypeId = val
      Case "3":
         accu214_3.revenueTypeId = val
      Case "4":
         accu214_4.revenueTypeId = val
      Case "5":
         accu214_5.revenueTypeId = val
      Case "6":
         accu214_6.revenueTypeId = val
   End Select
   
End Property

Public Property Get TransDate() As String
   Select Case mDocType
      Case "1":
         TransDate = accu214_1.TransDate
      Case "2":
         TransDate = accu214_2.TransDate
      Case "3":
         TransDate = accu214_3.TransDate
      Case "4":
         TransDate = accu214_4.TransDate
      Case "5":
         TransDate = accu214_5.TransDate
      Case "6":
         TransDate = accu214_6.TransDate
   End Select
End Property

Public Property Get revenueTypeId() As String

   Select Case mDocType
    Case "1":
       revenueTypeId = accu214_1.revenueTypeId
   End Select
   
End Property

Public Property Get InvId() As String
   InvId = mInvID
End Property

Public Property Let pRecName(val As String)
   mRecName = val
End Property

Public Property Let pRecPos(val As String)
   mRecPos = val
End Property

Public Property Let pSignName(val As String)
   mSignatoryName = val
End Property

Public Property Let pSignPos1(val As String)
   mSignatoryPos1 = val
End Property

Public Property Let pSignPos2(val As String)
   mSignatoryPos2 = val
End Property

Public Property Let pSignPos3(val As String)
   mSignatoryPos3 = val
End Property

Public Property Let pWarnDocNo(val As String)
   mWarnDocNo = val
End Property

Public Property Let pWarnDocID(val As String)
   mWarnDocID = val
End Property

Public Sub ResetForm()
On Error GoTo ErrHandle

   With accu214_1
      Set .ClsLockUI = mLock
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   
   With accu214_2
      Set .ClsLockUI = mLock
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   
   With accu214_3
      Set .ClsLockUI = mLock
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   
   With accu214_4
      Set .ClsLockUI = mLock
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   
   With accu214_5
      Set .ClsLockUI = mLock
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   
   With accu214_6
      Set .ClsLockUI = mLock
      .Visible = False
      .Top = 0
      .Left = 0
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ResetForm")
   err.Raise gErrhandler.LastErrNo, "ResetForm", gErrhandler.LastErrMsg
End Sub

Public Function AddVarInput(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Select Case mDocType
      Case "1":
         Call accu214_1.AddVarInput(pSASD)
      Case "2":
         Call accu214_2.AddVarInput(pSASD)
      Case "3":
         Call accu214_3.AddVarInput(pSASD)
      Case "4":
         Call accu214_4.AddVarInput(pSASD)
      Case "5":
         Call accu214_5.AddVarInput(pSASD)
      Case "6":
         Call accu214_6.AddVarInput(pSASD)
   End Select
   AddVarInput = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarInput")
   err.Raise gErrhandler.LastErrNo, "AddVarInput", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Select Case mDocType
      Case "1":
         If Not accu214_1.ValidateData Then GoTo BEFORE_EXIT
      Case "2":
         If Not accu214_2.ValidateData Then GoTo BEFORE_EXIT
      Case "3":
         If Not accu214_3.ValidateData Then GoTo BEFORE_EXIT
      Case "4":
         If Not accu214_4.ValidateData Then GoTo BEFORE_EXIT
      Case "5":
         If Not accu214_5.ValidateData Then GoTo BEFORE_EXIT
      Case "6":
         If Not accu214_6.ValidateData Then GoTo BEFORE_EXIT
   End Select
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Public Function SetMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   iMode = sMode
   
   If iMode = Initial Then
      UserControl.Extender.TabStop = False
   Else
      UserControl.Extender.TabStop = True
   End If
   
   Select Case mDocType
      Case "1":
         Call accu214_1.SetMode(sMode)
      Case "2":
         Call accu214_2.SetMode(sMode)
      Case "3":
         Call accu214_3.SetMode(sMode)
      Case "4":
         Call accu214_4.SetMode(sMode)
      Case "5":
         Call accu214_5.SetMode(sMode)
      Case "6":
         Call accu214_6.SetMode(sMode)
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Function

Public Function UnloadCtrl()
On Error GoTo ErrHandle
   Dim i As Long
   
   Call accu214_1.UnloadControl
   Call accu214_2.UnloadControl
   Call accu214_3.UnloadControl
   Call accu214_4.UnloadControl
   Call accu214_5.UnloadControl
   Call accu214_6.UnloadControl
   
   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadCtrl")
   err.Raise gErrhandler.LastErrNo, "UnloadCtrl", gErrhandler.LastErrMsg
End Function

Public Function Rebine(ByVal rcode As Long)
On Error GoTo ErrHandle
   Select Case mDocType
      Case "1":
         accu214_1.Visible = True
         Call accu214_1.SetMode(iMode)
         Call accu214_1.Rebine(rcode)
         
      Case "2":
         accu214_2.Visible = True
         Call accu214_2.SetMode(iMode)
         Call accu214_2.Rebine(rcode)
      Case "3":
         accu214_3.Visible = True
         Call accu214_3.SetMode(iMode)
         Call accu214_3.Rebine(rcode)
      Case "4":
         accu214_4.Visible = True
         Call accu214_4.SetMode(iMode)
         Call accu214_4.Rebine(rcode)
      Case "5":
         accu214_5.Visible = True
         Call accu214_5.SetMode(iMode)
         Call accu214_5.Rebine(rcode)
      Case "6":
         accu214_6.Visible = True
         Call accu214_6.SetMode(iMode)
         Call accu214_6.Rebine(rcode)
         
   End Select
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function

Public Function Refresh()
On Error GoTo ErrHandle
   
   Call ResetForm
   Select Case mDocType
      Case "1":
         Call accu214_1.ClearField(True)
         accu214_1.Visible = True
         Call accu214_1.SetMode(iMode)
         accu214_1.budgetYear = mBudgetYear
         accu214_1.pRecName = mRecName
         accu214_1.pRecPos = mRecPos
         accu214_1.pSignName = mSignatoryName
         accu214_1.pSignPos1 = mSignatoryPos1
         accu214_1.pSignPos2 = mSignatoryPos2
         accu214_1.pSignPos3 = mSignatoryPos3
      
      Case "2":
         Call accu214_2.ClearField(True)
         accu214_2.Visible = True
         Call accu214_2.SetMode(iMode)
         accu214_2.budgetYear = mBudgetYear
         accu214_2.pRecName = mRecName
         accu214_2.pRecPos = mRecPos
         accu214_2.pSignName = mSignatoryName
         accu214_2.pSignPos1 = mSignatoryPos1
         accu214_2.pSignPos2 = mSignatoryPos2
         accu214_2.pSignPos3 = mSignatoryPos3
      
      Case "3":
         Call accu214_3.ClearField(True)
         accu214_3.Visible = True
         Call accu214_3.SetMode(iMode)
         Call accu214_3.LoadCombo
         accu214_3.budgetYear = mBudgetYear
         accu214_3.pRecName = mRecName
         accu214_3.pRecPos = mRecPos
         accu214_3.pSignName = mSignatoryName
         accu214_3.pSignPos1 = mSignatoryPos1
         accu214_3.pSignPos2 = mSignatoryPos2
         accu214_3.pSignPos3 = mSignatoryPos3
      
      Case "4":
         Call accu214_4.ClearField(True)
         accu214_4.Visible = True
         Call accu214_4.SetMode(iMode)
         accu214_4.budgetYear = mBudgetYear
         accu214_4.pRecName = mRecName
         accu214_4.pRecPos = mRecPos
         accu214_4.pSignName = mSignatoryName
         accu214_4.pSignPos1 = mSignatoryPos1
         accu214_4.pSignPos2 = mSignatoryPos2
         accu214_4.pSignPos3 = mSignatoryPos3
      
      Case "5":
         Call accu214_5.ClearField(True)
         accu214_5.Visible = True
         Call accu214_5.SetMode(iMode)
         accu214_5.budgetYear = mBudgetYear
         accu214_5.pRecName = mRecName
         accu214_5.pRecPos = mRecPos
         accu214_5.pSignName = mSignatoryName
         accu214_5.pSignPos1 = mSignatoryPos1
         accu214_5.pSignPos2 = mSignatoryPos2
         accu214_5.pSignPos3 = mSignatoryPos3
      
      Case "6":
         Call accu214_6.ClearField(True)
         accu214_6.Visible = True
         Call accu214_6.SetMode(iMode)
         accu214_6.budgetYear = mBudgetYear
         accu214_6.pRecName = mRecName
         accu214_6.pRecPos = mRecPos
         accu214_6.pSignName = mSignatoryName
         accu214_6.pSignPos1 = mSignatoryPos1
         accu214_6.pSignPos2 = mSignatoryPos2
         accu214_6.pSignPos3 = mSignatoryPos3
      
         
   End Select
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh")
   err.Raise gErrhandler.LastErrNo, "Refresh", gErrhandler.LastErrMsg
End Function

Private Sub accu214_1_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu214_2_InvlidPrecondition(ControlName As String)
    RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu214_3_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu214_4_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu214_5_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu214_6_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub UserControl_Initialize()
On Error GoTo ErrHandle
   Dim i As Long
   
   UserControl.Width = 11505
   UserControl.Height = 4455  '11505
   With accu214_1
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   
   With accu214_2
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   
   With accu214_3
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   
   With accu214_4
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   
   With accu214_5
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu214_6
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
'   UserControl.Extender.TabStop = False
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserControl_Initialize")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function ClearField(Optional bClearHeader As Boolean = True)
On Error GoTo ErrHandle
   Select Case mDocType
      Case "1":
         Call accu214_1.ClearField(bClearHeader)
      Case "2":
         Call accu214_2.ClearField(bClearHeader)
      Case "3":
         Call accu214_3.ClearField(bClearHeader)
      Case "4":
         Call accu214_4.ClearField(bClearHeader)
      Case "5":
         Call accu214_5.ClearField(bClearHeader)
      Case "6":
         Call accu214_6.ClearField(bClearHeader)
      Case Else
         Call accu214_1.ClearField(bClearHeader)
         Call accu214_2.ClearField(bClearHeader)
         Call accu214_3.ClearField(bClearHeader)
         Call accu214_4.ClearField(bClearHeader)
         Call accu214_5.ClearField(bClearHeader)
         Call accu214_6.ClearField(bClearHeader)
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function

Public Function OnBudgetYearChange(pBudgetYear As String)
On Error GoTo ErrHandle
   mBudgetYear = pBudgetYear
   Select Case mDocType
      Case "1":
         accu214_1.budgetYear = mBudgetYear
      Case "2":
         accu214_2.budgetYear = mBudgetYear
      Case "3":
         accu214_3.budgetYear = mBudgetYear
      Case "4":
         accu214_4.budgetYear = mBudgetYear
      Case "5":
         accu214_5.budgetYear = mBudgetYear
      Case "6":
         accu214_6.budgetYear = mBudgetYear
         
         
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnBudgetYearChange")
   err.Raise gErrhandler.LastErrNo, "OnBudgetYearChange", gErrhandler.LastErrMsg
End Function

Public Function SetModeApprove()
On Error GoTo ErrHandle

   Select Case mDocType
      Case "1":
         Call accu214_1.SetModeApprove
      Case "2":
         Call accu214_2.SetModeApprove
      Case "3":
         Call accu214_3.SetModeApprove
      Case "4":
         Call accu214_4.SetModeApprove
      Case "5":
         Call accu214_5.SetModeApprove
      Case "6":
         Call accu214_6.SetModeApprove
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeApprove")
   err.Raise gErrhandler.LastErrNo, "SetModeApprove", gErrhandler.LastErrMsg
End Function

Public Function AddVarApprove(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   
   Select Case mDocType
      Case "1":
         AddVarApprove = accu214_1.AddVarApprove(pSASD)
      Case "2":
         AddVarApprove = accu214_2.AddVarApprove(pSASD)
      Case "3":
         AddVarApprove = accu214_3.AddVarApprove(pSASD)
      Case "4":
         AddVarApprove = accu214_4.AddVarApprove(pSASD)
      Case "5":
         AddVarApprove = accu214_5.AddVarApprove(pSASD)
      Case "6":
         AddVarApprove = accu214_6.AddVarApprove(pSASD)
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarApprove")
   err.Raise gErrhandler.LastErrNo, "AddVarApprove", gErrhandler.LastErrMsg
End Function

Public Function ValidateDataApprove() As Boolean
On Error GoTo ErrHandle
   
   Select Case mDocType
      Case "1":
         ValidateDataApprove = accu214_1.ValidateDataApprove
      Case "2":
         ValidateDataApprove = accu214_2.ValidateDataApprove
      Case "3":
         ValidateDataApprove = accu214_3.ValidateDataApprove
      Case "4":
         ValidateDataApprove = accu214_4.ValidateDataApprove
      Case "5":
         ValidateDataApprove = accu214_5.ValidateDataApprove
      Case "6":
         ValidateDataApprove = accu214_6.ValidateDataApprove
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataApprove")
   err.Raise gErrhandler.LastErrNo, "ValidateDataApprove", gErrhandler.LastErrMsg
End Function

Public Function SetModeTrans()
On Error GoTo ErrHandle

   Select Case mDocType
      Case "1":
         Call accu214_1.SetModeTrans
      Case "2":
         Call accu214_2.SetModeTrans
      Case "3":
         Call accu214_3.SetModeTrans
      Case "4":
         Call accu214_4.SetModeTrans
      Case "5":
         Call accu214_5.SetModeTrans
      Case "6":
         Call accu214_6.SetModeTrans
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeTrans")
   err.Raise gErrhandler.LastErrNo, "SetModeTrans", gErrhandler.LastErrMsg
End Function

Public Function AddVarTrans(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   
   Select Case mDocType
      Case "1":
         AddVarTrans = accu214_1.AddVarTrans(pSASD)
      Case "2":
         AddVarTrans = accu214_2.AddVarTrans(pSASD)
      Case "3":
         AddVarTrans = accu214_3.AddVarTrans(pSASD)
      Case "4":
         AddVarTrans = accu214_4.AddVarTrans(pSASD)
      Case "5":
         AddVarTrans = accu214_5.AddVarTrans(pSASD)
      Case "6":
         AddVarTrans = accu214_6.AddVarTrans(pSASD)
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarTrans")
   err.Raise gErrhandler.LastErrNo, "AddVarTrans", gErrhandler.LastErrMsg
End Function

Public Function ValidateDataTrans() As Boolean
On Error GoTo ErrHandle
   
   Select Case mDocType
      Case "1":
         ValidateDataTrans = accu214_1.ValidateDataTrans
      Case "2":
         ValidateDataTrans = accu214_2.ValidateDataTrans
      Case "3":
         ValidateDataTrans = accu214_3.ValidateDataTrans
      Case "4":
         ValidateDataTrans = accu214_4.ValidateDataTrans
      Case "5":
         ValidateDataTrans = accu214_5.ValidateDataTrans
      Case "6":
         ValidateDataTrans = accu214_6.ValidateDataTrans
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataTrans")
   err.Raise gErrhandler.LastErrNo, "ValidateDataTrans", gErrhandler.LastErrMsg
End Function

Private Sub UserControl_Terminate()
On Error GoTo ErrHandle
   Call accu214_1.UnloadControl
   Call accu214_2.UnloadControl
   Call accu214_3.UnloadControl
   Call accu214_4.UnloadControl
   Call accu214_5.UnloadControl
   Call accu214_6.UnloadControl
   
   Set mLock = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserControl_Terminate")
   err.Raise gErrhandler.LastErrNo, "UserControl_Terminate", gErrhandler.LastErrMsg
End Sub

Public Function OnListWarning(refDocNo As String, Optional refDocId As String = "") As Boolean
On Error GoTo ErrHandle

   Select Case mDocType
      Case "1":
         Call accu214_1.OnListWarning(refDocNo)
      Case "3":
         Call accu214_3.OnListWarning(refDocNo, refDocId)
   End Select
   
   OnListWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnListWarning")
   err.Raise gErrhandler.LastErrNo, "OnListWarning", gErrhandler.LastErrMsg
End Function

