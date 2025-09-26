VERSION 5.00
Begin VB.UserControl ACCU224 
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   8715
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11595
   ScaleHeight     =   8715
   ScaleWidth      =   11595
   Begin EMS.ACCU224_11 accu224_11 
      Height          =   1545
      Left            =   2250
      TabIndex        =   10
      Top             =   4890
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   2725
   End
   Begin EMS.ACCU224_10 accu224_10 
      Height          =   1665
      Left            =   480
      TabIndex        =   9
      Top             =   4830
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   2937
   End
   Begin EMS.ACCU224_7 accu224_7 
      Height          =   1395
      Left            =   7830
      TabIndex        =   8
      Top             =   6690
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   2461
   End
   Begin EMS.ACCU224_9 accu224_9 
      Height          =   1485
      Left            =   8700
      TabIndex        =   7
      Top             =   6660
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   2619
   End
   Begin EMS.ACCU224_6 accu224_6 
      Height          =   1485
      Left            =   6600
      TabIndex        =   6
      Top             =   6600
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   2619
   End
   Begin EMS.ACCU224_5 accu224_5 
      Height          =   1455
      Left            =   5550
      TabIndex        =   5
      Top             =   6630
      Width           =   945
      _ExtentX        =   3096
      _ExtentY        =   2566
   End
   Begin EMS.ACCU224_4 accu224_4 
      Height          =   1545
      Left            =   4650
      TabIndex        =   4
      Top             =   6690
      Width           =   795
      _ExtentX        =   3201
      _ExtentY        =   3625
   End
   Begin EMS.ACCU224_8 accu224_8 
      Height          =   1725
      Left            =   3180
      TabIndex        =   3
      Top             =   6540
      Width           =   1365
      _ExtentX        =   3149
      _ExtentY        =   3519
   End
   Begin EMS.ACCU224_3 accu224_3 
      Height          =   1575
      Left            =   2160
      TabIndex        =   2
      Top             =   6630
      Width           =   915
      _ExtentX        =   3836
      _ExtentY        =   3466
   End
   Begin EMS.ACCU224_2 accu224_2 
      Height          =   1485
      Left            =   900
      TabIndex        =   1
      Top             =   6600
      Width           =   1065
      _ExtentX        =   3360
      _ExtentY        =   3519
   End
   Begin EMS.ACCU224_1 accu224_1 
      Height          =   4575
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   8070
   End
End
Attribute VB_Name = "ACCU224"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME  As String = "ACCU224"
Private Const SCREEN_ID  As String = "ACCU224"
Private Const TITLE_NAME  As String = "ACCU224"
Event InvlidPrecondition(ControlName As String)
Private iMode As Enum_ScrMode
Private mBudgetYear As String
Private mDocType As String
Private mRCode As Long
Private mVatFlag As String
Private mSendFlag As String
Private mRcpDate As String
Private mRcpNo As String
Private mVatPercent As String
Private mChkInvVal As String
Private mE13Flag As String
Private mWarnId As String
Private mDohId As String

Public Property Let VatPercent(val As String)
   mVatPercent = val
End Property

Public Property Let VatFlag(val As String)
   mVatFlag = val
End Property

Public Property Let SendFlag(val As String)
   mSendFlag = val
End Property

Public Property Let chkInv(val As String)
   mChkInvVal = val
End Property

Public Property Let e13Flag(val As String)
   mE13Flag = val
End Property

Public Property Let warnId(val As String)
   mWarnId = val
End Property

Public Property Let dohId(val As String)
   mDohId = val
End Property

Public Property Let rcpNo(val As String)
   mRcpNo = val
   Select Case mDocType
      Case "1":
         accu224_1.rcpNo = val
      Case "2":
         accu224_2.rcpNo = val
      Case "3":
         accu224_3.rcpNo = val
      Case "4":
         accu224_4.rcpNo = val
      Case "5":
         accu224_6.rcpNo = val
      Case "6":
         accu224_7.rcpNo = val
      Case "7":
         accu224_5.rcpNo = val
      Case "8":
         accu224_8.rcpNo = val
      Case "9":
         accu224_9.rcpNo = val
      Case "9":
         accu224_9.rcpNo = val
      Case "10":
         accu224_10.rcpNo = val
      Case "11":
         accu224_11.rcpNo = val
   End Select
End Property


Public Property Get rcpNo() As String

   Select Case mDocType
    Case "1":
      rcpNo = accu224_1.rcpNo
    Case "2":
      rcpNo = accu224_2.rcpNo
    Case "3":
      rcpNo = accu224_3.rcpNo
    Case "4":
      rcpNo = accu224_4.rcpNo
    Case "5":
      rcpNo = accu224_6.rcpNo
    Case "6":
      rcpNo = accu224_7.rcpNo
    Case "7":
      rcpNo = accu224_5.rcpNo
    Case "8":
      rcpNo = accu224_8.rcpNo
    Case "9":
      rcpNo = accu224_9.rcpNo
    Case "10":
      rcpNo = accu224_10.rcpNo
    Case "11":
      rcpNo = accu224_11.rcpNo
   End Select
   
End Property

Public Property Let revenueTypeId(val As String)

   Select Case mDocType
      Case "1":
         accu224_1.revenueTypeId = val
      Case "2":
         accu224_2.revenueTypeId = val
      Case "3":
         accu224_3.revenueTypeId = val
      Case "4":
         accu224_4.revenueTypeId = val
      Case "5":
         accu224_6.revenueTypeId = val
      Case "6":
         accu224_7.revenueTypeId = val
      Case "7":
         accu224_5.revenueTypeId = val
      Case "8":
         accu224_8.revenueTypeId = val
      Case "9":
         accu224_9.revenueTypeId = val
      Case "10":
         accu224_10.revenueTypeId = val
      Case "11":
         accu224_11.revenueTypeId = val
   End Select
   
End Property


Public Property Get revenueTypeId() As String

   Select Case mDocType
    Case "1":
      revenueTypeId = accu224_1.revenueTypeId
    Case "2":
      revenueTypeId = accu224_2.revenueTypeId
    Case "3":
      revenueTypeId = accu224_3.revenueTypeId
    Case "4":
      revenueTypeId = accu224_4.revenueTypeId
    Case "5":
      revenueTypeId = accu224_6.revenueTypeId
    Case "6":
      revenueTypeId = accu224_7.revenueTypeId
    Case "7":
      revenueTypeId = accu224_5.revenueTypeId
    Case "8":
      revenueTypeId = accu224_8.revenueTypeId
    Case "9":
      revenueTypeId = accu224_9.revenueTypeId
   Case "10":
      revenueTypeId = accu224_10.revenueTypeId
   Case "11":
      revenueTypeId = accu224_11.revenueTypeId
   End Select
   
End Property

Public Property Set ClsLockUI(val As ClsLockUI)
   Set mLock = val
End Property

Public Property Let RcpDate(val As String)
   mRcpDate = val
End Property

Public Property Let budgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Let DocType(val As String)
   mDocType = val
End Property

Public Function Insert(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Select Case mDocType
      Case "1":
           Insert = accu224_1.A2_InsRentReceipt(pSASD)
           mRcpNo = accu224_1.rcpNo
      Case "2":
           Insert = accu224_2.A2_InsDisposalReceipt(pSASD)
           mRcpNo = accu224_2.rcpNo
      Case "3":
           Insert = accu224_3.A2_InsFatalityReceipt(pSASD)
           mRcpNo = accu224_3.rcpNo
      Case "4":
           Insert = accu224_4.A2_InsFineReceipt(pSASD)
           mRcpNo = accu224_4.rcpNo
      Case "5":
           Insert = accu224_6.A2_InsBailReceipt(pSASD)
           mRcpNo = accu224_6.rcpNo
      Case "6":
           Insert = accu224_7.A2_InsBailEmpReceipt(pSASD)
           mRcpNo = accu224_7.rcpNo
      Case "7":
           Insert = accu224_5.A2_InsReceipt(pSASD)
           mRcpNo = accu224_5.rcpNo
      Case "8":
           Insert = accu224_8.A2_InsBorrowReceipt(pSASD)
           mRcpNo = accu224_8.rcpNo
      Case "9":
           Insert = accu224_9.A2_InsStipendReceipt(pSASD)
           mRcpNo = accu224_9.rcpNo
      Case "10":
           Insert = accu224_10.A2_InsReturnReceipt(pSASD)
           mRcpNo = accu224_10.rcpNo
      Case "11":
           Insert = accu224_11.A2_InsDepositReceipt(pSASD)
           mRcpNo = accu224_11.rcpNo
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Insert")
   err.Raise gErrhandler.LastErrNo, "Insert", gErrhandler.LastErrMsg
End Function

Public Property Get rcode() As Long

   Select Case mDocType
      Case "1":
            rcode = accu224_1.rcode
      Case "2":
            rcode = accu224_2.rcode
      Case "3":
            rcode = accu224_3.rcode
      Case "4":
            rcode = accu224_4.rcode
      Case "5":
            rcode = accu224_6.rcode
      Case "6":
            rcode = accu224_7.rcode
      Case "7":
            rcode = accu224_5.rcode
      Case "8":
            rcode = accu224_8.rcode
      Case "9":
            rcode = accu224_9.rcode
      Case "10":
            rcode = accu224_10.rcode
      Case "11":
            rcode = accu224_11.rcode
      Case Else:
      
   End Select
End Property

Public Sub InitControl(cbo As ComboBox, mArray As CgrdArray, pHavePermissionBankTransf)
On Error GoTo ErrHandle

   Call accu224_1.InitControl(cbo, mArray, pHavePermissionBankTransf)
   Call accu224_2.InitControl(cbo, mArray, pHavePermissionBankTransf)
   Call accu224_3.InitControl(cbo, mArray)
   Call accu224_4.InitControl(cbo, mArray)
   Call accu224_6.InitControl(cbo, mArray)
   Call accu224_7.InitControl(cbo, mArray)
   Call accu224_5.InitControl(cbo, mArray)
   Call accu224_8.InitControl(cbo, mArray, pHavePermissionBankTransf)
   Call accu224_9.InitControl(cbo, mArray, pHavePermissionBankTransf)
   Call accu224_10.InitControl(cbo, mArray, pHavePermissionBankTransf)
   Call accu224_11.InitControl(cbo, mArray)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitControl")
   err.Raise gErrhandler.LastErrNo, "InitControl", gErrhandler.LastErrMsg
End Sub

Public Sub ResetForm()
On Error GoTo ErrHandle

   With accu224_1
      Set .ClsLockUI = mLock
      Call .ClearField(True, True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_2
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_3
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_4
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_6
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_5
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_7
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_8
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_9
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_10
      Set .ClsLockUI = mLock
      Call .ClearField(True)
      .Visible = False
      .Top = 0
      .Left = 0
   End With
   With accu224_11
      Set .ClsLockUI = mLock
      Call .ClearField(True)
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
         If Not accu224_1.ValidateData Then GoTo BEFORE_EXIT
      Case "2":
         If Not accu224_2.ValidateData Then GoTo BEFORE_EXIT
      
      Case "3":
         If Not accu224_3.ValidateData Then GoTo BEFORE_EXIT
      
      Case "4":
         If Not accu224_4.ValidateData Then GoTo BEFORE_EXIT
      
      Case "5":
         If Not accu224_6.ValidateData Then GoTo BEFORE_EXIT
      Case "6":
         If Not accu224_7.ValidateData Then GoTo BEFORE_EXIT
      
      Case "7":
         If Not accu224_5.ValidateData Then GoTo BEFORE_EXIT
      Case "8":
         If Not accu224_8.ValidateData Then GoTo BEFORE_EXIT
      Case "9":
         If Not accu224_9.ValidateData Then GoTo BEFORE_EXIT
      Case "10":
         If Not accu224_10.ValidateData Then GoTo BEFORE_EXIT
      Case "11":
         If Not accu224_11.ValidateData Then GoTo BEFORE_EXIT
      Case Else:
      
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
         Call accu224_1.SetMode(sMode)
      Case "2":
         Call accu224_2.SetMode(sMode)
      Case "3":
         Call accu224_3.SetMode(sMode)
      
      Case "4":
         Call accu224_4.SetMode(sMode)
      
      Case "5":
         Call accu224_6.SetMode(sMode)
      Case "6":
         Call accu224_7.SetMode(sMode)
      
      Case "7":
         Call accu224_5.SetMode(sMode)
      Case "8":
         Call accu224_8.SetMode(sMode)
      Case "9":
         Call accu224_9.SetMode(sMode)
      Case "10":
         Call accu224_10.SetMode(sMode)
      Case "11":
         Call accu224_11.SetMode(sMode)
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
   
   Call accu224_1.UnloadControl
   Call accu224_2.UnloadControl
   Call accu224_3.UnloadControl
   Call accu224_4.UnloadControl
   Call accu224_6.UnloadControl
   Call accu224_7.UnloadControl
   Call accu224_5.UnloadControl
   Call accu224_8.UnloadControl
   Call accu224_9.UnloadControl
   Call accu224_10.UnloadControl
   Call accu224_11.UnloadControl
   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadCtrl")
   err.Raise gErrhandler.LastErrNo, "UnloadCtrl", gErrhandler.LastErrMsg
End Function

Public Function Rebine(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Select Case mDocType
      Case "1":
         accu224_1.Visible = True
         Call accu224_1.SetMode(iMode)
         Rebine = accu224_1.Rebine(rcode, pSASD)

      Case "2":
         accu224_2.Visible = True
         Call accu224_2.SetMode(iMode)
         Rebine = accu224_2.Rebine(rcode, pSASD)
      Case "3":
         accu224_3.Visible = True
         Call accu224_3.SetMode(iMode)
         Rebine = accu224_3.Rebine(rcode, pSASD)
      Case "4":
         accu224_4.Visible = True
         Call accu224_4.SetMode(iMode)
         Rebine = accu224_4.Rebine(rcode, pSASD)
      Case "5":
         accu224_6.Visible = True
         Call accu224_6.SetMode(iMode)
         Rebine = accu224_6.Rebine(rcode, pSASD)
      Case "6":
         accu224_7.Visible = True
         Call accu224_7.SetMode(iMode)
         Rebine = accu224_7.Rebine(rcode, pSASD)
      Case "7":
         accu224_5.Visible = True
         Call accu224_5.SetMode(iMode)
         Rebine = accu224_5.Rebine(rcode, pSASD)
      Case "8":
         accu224_8.Visible = True
         Call accu224_8.SetMode(iMode)
         Rebine = accu224_8.Rebine(rcode, pSASD)
      Case "9":
         accu224_9.Visible = True
         Call accu224_9.SetMode(iMode)
         Rebine = accu224_9.Rebine(rcode, pSASD)
      Case "10":
         accu224_10.Visible = True
         Call accu224_10.SetMode(iMode)
         Rebine = accu224_10.Rebine(rcode, pSASD)
      Case "11":
         accu224_11.Visible = True
         Call accu224_11.SetMode(iMode)
         Rebine = accu224_11.Rebine(rcode, pSASD)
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
         Call accu224_1.ClearField(True)
         accu224_1.Visible = True
         accu224_1.checkInv = mChkInvVal
         Call accu224_1.SetMode(iMode)
         accu224_1.budgetYear = mBudgetYear
         accu224_1.SetDefaultControl
         accu224_1.VatFlag = (mVatFlag = "Y")
         accu224_1.SendFlag = mSendFlag
         accu224_1.RcpDate = mRcpDate
         accu224_1.VatPercent = mVatPercent
         
      Case "2":
         With accu224_2
            Call .ClearField(True)
            .Visible = True
            Call .SetMode(iMode)
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            .VatPercent = mVatPercent
         End With
         
      Case "3":
         With accu224_3
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            Call .SetMode(iMode)
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
         End With
         
      Case "4":
         With accu224_4
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            Call .SetMode(iMode)
         End With
         
      Case "5":
         With accu224_6
            Call .ClearField(True, revenueTypeId)
            .Visible = True
            .VatPercent = mVatPercent
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            
            Call .SetMode(iMode)
         End With
      Case "6":
         With accu224_7
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            Call .SetMode(iMode)
         End With
      Case "7":
         With accu224_5
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            Call .SetMode(iMode)
         End With
         
      Case "8":
         With accu224_8
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            Call .SetMode(iMode)
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
         End With
         
      Case "9":
         With accu224_9
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            Call .SetMode(iMode)
         End With
      Case "10":
         With accu224_10
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            Call .SetMode(iMode)
         End With
      Case "11":
         With accu224_11
            Call .ClearField(True)
            .Visible = True
            .VatPercent = mVatPercent
            .budgetYear = mBudgetYear
            .SetDefaultControl
            .VatFlag = (mVatFlag = "Y")
            .SendFlag = mSendFlag
            .RcpDate = mRcpDate
            Call .SetMode(iMode)
         End With
   End Select
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh")
   err.Raise gErrhandler.LastErrNo, "Refresh", gErrhandler.LastErrMsg
End Function


Private Sub accu224_1_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_2_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_3_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_4_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_6_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_5_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_7_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_8_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_9_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_10_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub accu224_11_InvlidPrecondition(ControlName As String)
   RaiseEvent InvlidPrecondition(ControlName)
End Sub

Private Sub UserControl_Initialize()
On Error GoTo ErrHandle
   Dim i As Long
   
   UserControl.Width = 11505
   UserControl.Height = 4575  '11505
   With accu224_1
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_2
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_3
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_4
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_6
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_5
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_7
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_8
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_9
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_10
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
   With accu224_11
      .Visible = False
      .Top = 0
      .Left = 0
      .Height = UserControl.Height
      .Width = UserControl.Width
   End With
  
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
         Call accu224_1.ClearField(bClearHeader)
      Case "2":
         Call accu224_2.ClearField(bClearHeader)
      Case "3":
         Call accu224_3.ClearField(bClearHeader)
      Case "4":
         Call accu224_4.ClearField(bClearHeader)
      Case "5":
         Call accu224_6.ClearField(bClearHeader)
      Case "6":
         Call accu224_7.ClearField(bClearHeader)
      Case "7":
         Call accu224_5.ClearField(bClearHeader)
      Case "8":
         Call accu224_8.ClearField(bClearHeader)
      Case "9":
         Call accu224_9.ClearField(bClearHeader)
      Case "10":
         Call accu224_10.ClearField(bClearHeader)
      Case "11":
         Call accu224_11.ClearField(bClearHeader)
      Case Else
         Call accu224_1.ClearField(bClearHeader)
         Call accu224_2.ClearField(bClearHeader)
         Call accu224_3.ClearField(bClearHeader)
         Call accu224_4.ClearField(bClearHeader)
         Call accu224_6.ClearField(bClearHeader)
         Call accu224_5.ClearField(bClearHeader)
         Call accu224_7.ClearField(bClearHeader)
         Call accu224_8.ClearField(bClearHeader)
         Call accu224_9.ClearField(bClearHeader)
         Call accu224_10.ClearField(bClearHeader)
         Call accu224_11.ClearField(bClearHeader)
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function

Public Function OnRcpDateChange(pRcpDate As String)
On Error GoTo ErrHandle

   mRcpDate = pRcpDate
   Select Case mDocType
      Case "1":
         accu224_1.RcpDate = mRcpDate
      Case "2":
         accu224_2.RcpDate = mRcpDate
      Case "3":
         accu224_3.RcpDate = mRcpDate
      Case "4":
         accu224_4.RcpDate = mRcpDate
      Case "5":
         accu224_6.RcpDate = mRcpDate
      Case "6":
         accu224_7.RcpDate = mRcpDate
      Case "7":
         accu224_5.RcpDate = mRcpDate
      Case "8":
         accu224_8.RcpDate = mRcpDate
      Case "9":
         accu224_9.RcpDate = mRcpDate
      Case "10":
         accu224_10.RcpDate = mRcpDate
      Case "11":
         accu224_11.RcpDate = mRcpDate
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RcpDateChange")
   err.Raise gErrhandler.LastErrNo, "RcpDateChange", gErrhandler.LastErrMsg
End Function

Public Function OnRcpNoChange(pRcpNo As String)
On Error GoTo ErrHandle
   mRcpNo = pRcpNo
   Select Case mDocType
      Case "1":
         accu224_1.rcpNo = mRcpNo
      Case "2":
         accu224_2.rcpNo = mRcpNo
      Case "3":
         accu224_3.rcpNo = mRcpNo
      Case "4":
         accu224_4.rcpNo = mRcpNo
      Case "5":
         accu224_6.rcpNo = mRcpNo
      Case "6":
         accu224_7.rcpNo = mRcpNo
      Case "7":
         accu224_5.rcpNo = mRcpNo
      Case "8":
         accu224_8.rcpNo = mRcpNo
      Case "9":
         accu224_9.rcpNo = mRcpNo
      Case "10":
         accu224_10.rcpNo = mRcpNo
      Case "11":
         accu224_11.rcpNo = mRcpNo
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnRcpNoChange")
   err.Raise gErrhandler.LastErrNo, "OnRcpNoChange", gErrhandler.LastErrMsg
End Function

Public Function OnBudgetYearChange(pBudgetYear As String)
On Error GoTo ErrHandle
   mBudgetYear = pBudgetYear
   Select Case mDocType
      Case "1":
         accu224_1.budgetYear = mBudgetYear
      Case "2":
         accu224_2.budgetYear = mBudgetYear
      Case "3":
         accu224_3.budgetYear = mBudgetYear
      Case "4":
         accu224_4.budgetYear = mBudgetYear
      Case "5":
         accu224_6.budgetYear = mBudgetYear
      Case "6":
         accu224_7.budgetYear = mBudgetYear
      Case "7":
         accu224_5.budgetYear = mBudgetYear
      Case "8":
         accu224_8.budgetYear = mBudgetYear
      Case "9":
         accu224_9.budgetYear = mBudgetYear
      Case "10":
         accu224_10.budgetYear = mBudgetYear
      Case "11":
         accu224_11.budgetYear = mBudgetYear
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnBudgetYearChange")
   err.Raise gErrhandler.LastErrNo, "OnBudgetYearChange", gErrhandler.LastErrMsg
End Function

Public Function OnListWarning(refDocNo As String) As Boolean
On Error GoTo ErrHandle
Dim rvTypeId As String

   Select Case mDocType
      Case "1":    'ค่าเช่า
         Call accu224_1.OnListWarning(refDocNo)
      Case "2":   'ค่าขายทอดตลาด
         Call accu224_2.OnListWarning(refDocNo, mE13Flag)
      Case "5":  'เงินหลักประกันสู้ราคาขายทอดตลาด
         Call accu224_6.OnListWarning(refDocNo, mE13Flag, mWarnId, mDohId)
   End Select
   
   OnListWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnListWarning")
   err.Raise gErrhandler.LastErrNo, "OnListWarning", gErrhandler.LastErrMsg
End Function

Public Function GetCboOfficer(ByRef cls As clsValidateCboOfficer) As Boolean
On Error GoTo ErrHandle
   
   Select Case mDocType
      Case "6":
         Call accu224_7.GetCboOfficer(cls)
      Case "9":
         Call accu224_9.GetCboOfficer(cls)
   End Select
   
   GetCboOfficer = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCboOfficer")
   err.Raise gErrhandler.LastErrNo, "GetCboOfficer", gErrhandler.LastErrMsg
End Function


