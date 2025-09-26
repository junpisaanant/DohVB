Attribute VB_Name = "modUtil_acc"
Option Explicit
Private Const MODULE_NAME As String = "modUtil_acc"

Public Enum Enum_TextBoxStyle
   TextBoxStyle_String = 0
   TextBoxStyle_Number
End Enum

Public Enum Enum_TextAlignment
   Align_Left = 0
   Align_Right
   Align_Center
   Align_Default
End Enum

Public Enum Enum_ClsAcc_ServiceName
   Normal = 0
   A2_LstDefaultJR
   A2_LstReceiptJR
   A2_LstSendJR
   A2_LstCBRefundJR
   A2_LstEMPRefundJR
   A2_LstReceiptRvJR
   A1_LstAdjustBankBalanceJR
   A2_LstWithdrawJr
End Enum

'Yearly budget transfering --------------
Public Enum EXP_COL
   C_EXP_ID = 0
   C_EXP_NAME
   C_BUDGET_AMT
   C_COUNT
End Enum
'##--------------------------------------

Public Function CloneMarray(frArray As CgrdArray, toArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim pData() As String
CloneMarray = False
   toArray.Clear
   For i = 1 To frArray.ItemCount
      ReDim pData(frArray.ColumnCount) As String
      For j = 0 To frArray.ColumnCount - 1
         pData(j) = frArray(i, j)
      Next j
      toArray.Add pData
   Next i
CloneMarray = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneMarray")
   err.Raise gErrhandler.LastErrNo, "CloneMarray", gErrhandler.LastErrMsg
End Function

Public Function ClearControlData(ctrl As control) As Boolean
On Error GoTo ErrHandle
   
   If TypeOf ctrl Is SmartTextBox Then
      ctrl.Text = ""
   ElseIf TypeOf ctrl Is MaskEdBox Then
      ctrl.Text = ClearMskEd(ctrl)
   ElseIf TypeOf ctrl Is ComboBox Then
      If ctrl.Style = 0 Then
         ctrl.Text = ""
      ElseIf ctrl.Style = 2 Then
         ctrl.listindex = -1
      End If
   ElseIf TypeOf ctrl Is CheckBox Then
      ctrl.value = vbUnchecked
   ElseIf TypeOf ctrl Is OptionButton Then
      ctrl.value = False
   ElseIf TypeOf ctrl Is ComboSelect Then
      ctrl.Text = ""
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearControlData")
   err.Raise gErrhandler.LastErrNo, "ClearControlData", gErrhandler.LastErrMsg
End Function
Public Function Unformat_Money(sData As String, Optional digit As Long = 2) As String
On Error GoTo ErrHandle
   
   If IsNumeric(sData) Then
      Unformat_Money = UnFormat_Number(sData, digit)
   Else
      Unformat_Money = Format_Number(0, digit, False)
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Unformat_Money")
   err.Raise gErrhandler.LastErrNo, "Unformat_Money", gErrhandler.LastErrMsg
End Function
Public Function Format_Money(sData As String, Optional ByVal digit As Integer = 2, Optional ByVal isRequireComma As Boolean = True, Optional ByVal isAccFormat As Boolean = True, Optional ByVal nullValueIs As String = "") As String
On Error GoTo ErrHandle
   
   If UnFormat_Number(sData) = 0 Or sData = "" Then
      Format_Money = IIf(isAccFormat, "-", nullValueIs)
   ElseIf CDbl(UnFormat_Number(sData)) < 0 Then
      Format_Money = IIf(isAccFormat, "(", "") & Format_Number(CDbl(UnFormat_Number(sData)) * IIf(isAccFormat, -1, 1), digit, isRequireComma) & IIf(isAccFormat, ")", "")
   Else
      Format_Money = Format_Number(sData, digit, isRequireComma)
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Money")
   err.Raise gErrhandler.LastErrNo, "Format_Money", gErrhandler.LastErrMsg
End Function
Public Function Unformat_Org(sData As String) As String
On Error GoTo ErrHandle

   Unformat_Org = Replace(Format_Org(sData, False), "_", "")
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Unformat_Org")
   err.Raise gErrhandler.LastErrNo, "Unformat_Org", gErrhandler.LastErrMsg
End Function
Public Function Format_Cr_Dr(sData As String, amtType As String, Optional bFirstDetail As Boolean = False) As String
On Error GoTo ErrHandle
   If amtType = "D" Then
      Format_Cr_Dr = Format_Debit(sData, bFirstDetail)
   ElseIf amtType = "C" Then
      Format_Cr_Dr = Format_Credit(sData, bFirstDetail)
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Cr_Dr")
   err.Raise gErrhandler.LastErrNo, "Format_Cr_Dr", gErrhandler.LastErrMsg
End Function
Public Function Format_Credit(sData As String, Optional bFirstDetail As Boolean = False) As String
On Error GoTo ErrHandle
Dim strSpace As String
   strSpace = Space$(10)
   If bFirstDetail Then
      Format_Credit = strSpace & "Cr. " & sData
   Else
      Format_Credit = strSpace & "      " & sData
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Credit")
   err.Raise gErrhandler.LastErrNo, "Format_Credit", gErrhandler.LastErrMsg
End Function
Public Function Format_Debit(sData As String, Optional bFirstDetail As Boolean = False) As String
On Error GoTo ErrHandle
Dim strSpace As String
   
   If bFirstDetail Then
      Format_Debit = "Dr. " & sData
   Else
      Format_Debit = "      " & sData
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Debit")
   err.Raise gErrhandler.LastErrNo, "Format_Debit", gErrhandler.LastErrMsg
End Function

Public Function getExamineStatusName(sData As String) As String
On Error GoTo ErrHandle

   Select Case sData
      Case EXAMINE_STATUS_R: getExamineStatusName = EXAMINE_STATUS_R_DESC
      Case EXAMINE_STATUS_W: getExamineStatusName = EXAMINE_STATUS_W_DESC
      Case EXAMINE_STATUS_S: getExamineStatusName = EXAMINE_STATUS_S_DESC
      Case EXAMINE_STATUS_N: getExamineStatusName = EXAMINE_STATUS_N_DESC
      Case EXAMINE_STATUS_A: getExamineStatusName = EXAMINE_STATUS_A_DESC
      Case Else: getExamineStatusName = ""
      
   End Select
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getExamineStatusName")
   err.Raise gErrhandler.LastErrNo, "getExamineStatusName", gErrhandler.LastErrMsg
End Function
Public Function getExamineStatus(sData As String) As String
On Error GoTo ErrHandle
   
   Select Case sData
      Case EXAMINE_STATUS_R_DESC: getExamineStatus = EXAMINE_STATUS_R
      Case EXAMINE_STATUS_W_DESC: getExamineStatus = EXAMINE_STATUS_W
      Case EXAMINE_STATUS_S_DESC: getExamineStatus = EXAMINE_STATUS_S
      Case EXAMINE_STATUS_N_DESC: getExamineStatus = EXAMINE_STATUS_N
      Case EXAMINE_STATUS_A_DESC: getExamineStatus = EXAMINE_STATUS_A
      Case Else: getExamineStatus = ""
      
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getExamineStatus")
   err.Raise gErrhandler.LastErrNo, "getExamineStatus", gErrhandler.LastErrMsg
End Function

Public Function GenerateTabSpace(sData As String, Optional bUseTab As Boolean = False) As String
On Error GoTo ErrHandle
   Dim cSpace As Long
   Dim i As Long
   cSpace = 3
   
   If Not bUseTab Then
      GenerateTabSpace = Space$(cSpace * Val(sData))
   Else
      GenerateTabSpace = ""
      For i = 1 To Val(sData)
         GenerateTabSpace = GenerateTabSpace & vbTab
      Next i
      
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GenerateTabSpace")
   err.Raise gErrhandler.LastErrNo, "GenerateTabSpace", gErrhandler.LastErrMsg
End Function

Public Function ChkDupGridData(mCArray As CgrdArray, sChkData As String, currRow As Long, COL As Long, Optional Caption As String = "") As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   
   ChkDupGridData = False
   
   For i = 1 To mCArray.ItemCount ' - 1
      If i = currRow Then GoTo NEXT_LOOP
      If mCArray(i, COL) = sChkData Then
         If Caption <> "" Then Call GetResMsg(0, GetMsg(Duplicate_Data, Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
NEXT_LOOP:
   Next i
   
   ChkDupGridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDupGridData")
   err.Raise gErrhandler.LastErrNo, "ChkDupGridData", gErrhandler.LastErrMsg
End Function


Public Function IsAccCodeFormat(ascii As Integer) As Boolean
On Error GoTo ErrHandle
IsAccCodeFormat = False
   
   
   If Not IsNumeric(Chr$(ascii)) And ascii <> Asc("/") Then GoTo BEFORE_EXIT
   
IsAccCodeFormat = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsAccCodeFormat")
   err.Raise gErrhandler.LastErrNo, "IsAccCodeFormat", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Renter_Ex(cboRenterType As ComboBox, txtRenterCode As control, _
                                       txtRenterName As control, ByVal pCaption As String, _
                                       Optional ByRef pClsRenter As clsRenter = Nothing, _
                                       Optional ByRef enumErr As Enum_ErrorType, _
                                       Optional ByVal isRequire As Boolean = False _
                                       , Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
AccValidate_Renter_Ex = False
Dim cls As clsRenter
Set cls = New clsRenter



   If Trim$(cboRenterType.Text) = "" And isRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทผู้เช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      enumErr = ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRenterCode.Text, pCaption, 5, 5, isRequire) Then
      enumErr = ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If
   
   If Not isRequire And txtRenterCode.Text = "" Then
      AccValidate_Renter_Ex = True
      GoTo BEFORE_EXIT
   End If

   
   If Trim$(txtRenterCode.tag) = "" Then
      If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, cls) Then
         enumErr = ERR_TYPE_TO
         GoTo BEFORE_EXIT
      End If
      If Not pClsRenter Is Nothing Then Set pClsRenter = cls
   End If
   
   
AccValidate_Renter_Ex = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Renter_Ex")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Renter_Ex", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Org(ByRef pData As String, ByVal pCaption As String, Optional ByVal isRequire As Boolean = False, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Org = False
   
   If Not isRequire Then
      If pData = gConstOrgFormat Then
         AccValidate_Org = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pData = gConstOrgFormat Then
     If isShowMsg Then MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
     GoTo BEFORE_EXIT
   End If
   
   pData = Replace(pData, "_", "0")
   
   If Len(Replace(Replace(pData, "-", ""), "_", "")) < 5 Then
     If isShowMsg Then MsgBox GetMsg(Invalid_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
     GoTo BEFORE_EXIT
   End If
   
   
   AccValidate_Org = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Org")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Org", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Org_Ex(mskOrgCode As MaskEdBox, txtOrgName As SmartTextBox, ByVal pCaption As String, Optional ByVal isRequire As Boolean = True, Optional outClsOrg As clsOrg = Nothing, Optional ByVal sSearchOptions As Enum_GetOrgOptions = ALL_ORG) As Boolean
On Error GoTo ErrHandle
   
   Dim clsOrg As clsOrg
   
   AccValidate_Org_Ex = False
   
   If Not isRequire Then
      If mskOrgCode.Text = gConstOrgFormat Then
         AccValidate_Org_Ex = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Org(mskOrgCode.Text, pCaption, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(mskOrgCode.tag) = 0 Then
      Set clsOrg = New clsOrg
      
      If Not GetOrg_Acc(clsOrg, mskOrgCode, sSearchOptions) Then
         GoTo BEFORE_EXIT
      End If
      
      mskOrgCode.Text = clsOrg.org_fullcode
      txtOrgName.Text = clsOrg.org_name
      mskOrgCode.tag = clsOrg.ORG_ID
      
      If Not outClsOrg Is Nothing Then
         Set outClsOrg = clsOrg
      End If
      
   End If
   
   AccValidate_Org_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Org_Ex")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Org_Ex", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Org_FromTo(ByVal pDataFrom As String, _
                                                                                    ByVal pDataTo As String, _
                                                                                    ByVal pCaptionFrom As String, _
                                                                                    ByVal pCaptionTo As String, _
                                                                                    Optional ByVal isRequireFrom As Boolean = False, _
                                                                                    Optional ByVal isRequireTo As Boolean = False, _
                                                                                    Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Org_FromTo = False
   
   If Not isRequireTo Then
      If pDataTo = gConstOrgFormat Then
         If Not AccValidate_Org(pDataFrom, pCaptionFrom, isRequireFrom) Then
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
         
         AccValidate_Org_FromTo = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Org(pDataFrom, pCaptionFrom, True) Then
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org(pDataTo, pCaptionTo, True) Then
      pErrType = Enum_ErrorType.ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If
   
   If pDataFrom > pDataTo Then
      MsgBox "ข้อมูล" & pCaptionFrom & " มากกว่า " & pCaptionTo & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   AccValidate_Org_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Org_FromTo")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Org_FromTo", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Org_FromTo_Ex(mskOrgCodeFrom As MaskEdBox, _
                                                                                          txtOrgNameFrom As SmartTextBox, _
                                                                                          mskOrgCodeTo As MaskEdBox, _
                                                                                          txtOrgNameTo As SmartTextBox, _
                                                                                          ByVal pCaptionFrom As String, _
                                                                                          ByVal pCaptionTo As String, _
                                                                                          Optional ByVal isRequireFrom As Boolean = False, _
                                                                                          Optional ByVal isRequireTo As Boolean = False, _
                                                                                          Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle
   
   Dim clsOrg As clsOrg
   
   AccValidate_Org_FromTo_Ex = False
   
   If Not AccValidate_Org_FromTo(mskOrgCodeFrom.Text, mskOrgCodeTo.Text, pCaptionFrom, pCaptionTo, isRequireFrom, isRequireTo, pErrType) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCodeFrom.Text <> gConstOrgFormat Then
      If Len(mskOrgCodeFrom.tag) = 0 Then
         Set clsOrg = New clsOrg
         
         If Not GetOrg_Acc(clsOrg, mskOrgCodeFrom) Then
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
         
         mskOrgCodeFrom.Text = clsOrg.org_fullcode
         txtOrgNameFrom.Text = clsOrg.org_name
         mskOrgCodeFrom.tag = clsOrg.ORG_ID
      End If
   End If
   
   If mskOrgCodeTo.Text <> gConstOrgFormat Then
      If Len(mskOrgCodeTo.tag) = 0 Then
         Set clsOrg = New clsOrg
         
         If Not GetOrg_Acc(clsOrg, mskOrgCodeTo) Then
            pErrType = Enum_ErrorType.ERR_TYPE_TO
            GoTo BEFORE_EXIT
         End If
         
         mskOrgCodeTo.Text = clsOrg.org_fullcode
         txtOrgNameTo.Text = clsOrg.org_name
         mskOrgCodeTo.tag = clsOrg.ORG_ID
      End If
   Else
      If mskOrgCodeFrom.Text <> gConstOrgFormat Then
         mskOrgCodeTo.Text = mskOrgCodeFrom.Text
         txtOrgNameTo.Text = txtOrgNameFrom.Text
         mskOrgCodeTo.tag = mskOrgCodeFrom.tag
      End If
   End If
   
   AccValidate_Org_FromTo_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Org_FromTo_Ex")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Org_FromTo_Ex", gErrhandler.LastErrMsg
End Function
Public Function AccValidate_BudgetYear(ByVal pData As String, Optional pCaption As String = "ปีงบประมาณ", Optional ByVal isRequire As Boolean = False) As Boolean
On Error GoTo ErrHandle

   If pData = "" And Not isRequire Then
      AccValidate_BudgetYear = True
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(pData, pCaption, 4, 4, isRequire) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(pData) Then
      MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องเป็นตัวเลขเท่านั้น]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Val(pData) < 2550 Or Val(pData) > 2575 Then
      MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องอยู่ระหว่างปี 2550 - 2575]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   AccValidate_BudgetYear = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_BudgetYear")
   err.Raise gErrhandler.LastErrNo, "AccValidate_BudgetYear", gErrhandler.LastErrMsg
End Function
Public Function AccValidate_Lengh(ByVal pData As String, ByVal pCaption As String, pMinLengh As Long, pMaxLengh As Long, Optional ByVal isRequire As Boolean = False, Optional ByVal isTrim As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Lengh = False
   
   If isTrim Then
      pData = Trim$(pData)
   End If
   
   If Len(pData) = 0 And Not isRequire Then
      AccValidate_Lengh = True
      GoTo BEFORE_EXIT
   End If
   
   If pData = "" Then
      MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If pMinLengh = pMaxLengh Then
      If Len(pData) <> pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องเท่ากับ " & pMinLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(pData) < pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่น้อยกว่า " & pMinLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      If Len(pData) > pMaxLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่เกิน " & pMaxLengh & " ตัวอักษร]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   AccValidate_Lengh = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Lengh")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Lengh", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_LenghWithUnit(ByVal pData As String, ByVal pCaption As String, pMinLengh As Long, pMaxLengh As Long, Optional ByVal isRequire As Boolean = False, Optional ByVal isTrim As Boolean = True, Optional ByVal pUnit As String = "ตัวอักษร") As Boolean
On Error GoTo ErrHandle
   
   AccValidate_LenghWithUnit = False
   
   If isTrim Then
      pData = Trim$(pData)
   End If
   
   If Len(pData) = 0 And Not isRequire Then
      AccValidate_LenghWithUnit = True
      GoTo BEFORE_EXIT
   End If
   
   If pData = "" Then
      MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If pMinLengh = pMaxLengh Then
      If Len(pData) <> pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องเท่ากับ " & pMinLengh & " " & pUnit & "]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   Else
      If Len(pData) < pMinLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่น้อยกว่า " & pMinLengh & " " & pUnit & "]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
      
      If Len(pData) > pMaxLengh Then
         MsgBox GetMsg(Invalid_Data, pCaption, " [ต้องไม่เกิน " & pMaxLengh & " " & pUnit & "]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   AccValidate_LenghWithUnit = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_LenghWithUnit")
   err.Raise gErrhandler.LastErrNo, "AccValidate_LenghWithUnit", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_CardID(ByVal pData As String, ByVal pCaption, Optional ByVal isRequire As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_CardID = False
   
   Dim strTmp As String
   
   If Not isRequire Then
      If pData = gConstCardIDFormat Or Len(pData) = 0 Then
         AccValidate_CardID = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pData = gConstCardIDFormat Then
      MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   strTmp = Replace(pData, "-", "")
   If Len(strTmp) <> 13 Then
      MsgBox GetMsg(Invalid_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(strTmp) Then
      MsgBox GetMsg(Invalid_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   AccValidate_CardID = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_CardID")
   err.Raise gErrhandler.LastErrNo, "AccValidate_CardID", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Account(ByVal pData As String, ByVal pCaption As String, Optional ByVal isRequire As Boolean = False, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Account = False
   
   If Not isRequire Then
      If pData = "" Then
         AccValidate_Account = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pData = "" Then
      If isShowMsg Then MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
     
   If Not IsNumeric(Replace(pData, "/", "")) Then
      If isShowMsg Then MsgBox GetMsg(Invalid_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
      
   AccValidate_Account = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Account")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Account", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Account_Ex(txtYear As SmartTextBox, txtAccCode As control, txtAccName As SmartTextBox, ByVal pCaption As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
      
   Dim sAcc_id As String
   Dim sAcc_code As String
   Dim sAcc_name As String
   
   AccValidate_Account_Ex = False
   
   If Not isRequire Then
      If txtAccCode.Text = "" Then
         AccValidate_Account_Ex = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Account(txtAccCode.Text, pCaption, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If txtAccName.Text = "" Then
      
      If Not GetAccountLookup(txtYear.Text, txtAccCode.Text, sAcc_id, sAcc_code, sAcc_name) Then
         GoTo BEFORE_EXIT
      End If
      
      txtAccName.Text = sAcc_name
      txtAccCode.Text = sAcc_code
      txtAccCode.tag = sAcc_id
   End If
   
   AccValidate_Account_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Account_Ex")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Account_Ex", gErrhandler.LastErrMsg
End Function

Public Function DrawUnderline(mVSP As SVSP, sUnderLineFlag As String, strFormat As String, colFr As Long, Optional colTo As Long = 0) As Boolean
On Error GoTo ErrHandle
Dim pCol() As Long
Dim adjY As Long
Dim adjY2 As Long
adjY = 100
   If sUnderLineFlag = "N" Then GoTo BEFORE_EXIT
   If colTo = 0 Then colTo = colFr
   With mVSP
      .currentY = .currentY - adjY
      Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, colFr, colTo)
      .currentY = .currentY + adjY
      If sUnderLineFlag = "D" Then
         adjY2 = 75
         .currentY = .currentY - adjY2
         Call DrawLineHorizonSpecial(mVSP, pCol, strFormat, colFr, colTo)
         .currentY = .currentY + adjY2
      End If
   End With

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DrawUnderline")
   err.Raise gErrhandler.LastErrNo, "DrawUnderline", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_String_FromTo(ByVal pDataFrom As String, _
                                           ByVal pDataTo As String, _
                                           Optional ByVal pCaptionFrom As String, _
                                           Optional ByVal pCaptionTo As String, _
                                           Optional ByVal isRequireFrom As Boolean, _
                                           Optional ByVal isRequireTo As Boolean, _
                                           Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle

   AccValidate_String_FromTo = False

   If Not isRequireTo Then
      If Len(pDataTo) = 0 Then
         If Len(pDataFrom) = 0 And isRequireFrom Then
            MsgBox GetMsg(Missing_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
         
         AccValidate_String_FromTo = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(pDataFrom) = 0 Then
      MsgBox GetMsg(Missing_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If Len(pDataTo) = 0 Then
      MsgBox GetMsg(Missing_Data, pCaptionTo), vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If

   If pDataTo < pDataFrom Then
      MsgBox "ข้อมูล" & pCaptionFrom & " มากกว่า " & pCaptionTo & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If

   AccValidate_String_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_String_FromTo")
   err.Raise gErrhandler.LastErrNo, "AccValidate_String_FromTo", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Number(ByVal pData As String, _
                                          Optional ByVal pCaption As String, _
                                          Optional ByVal isRequire As Boolean = False, _
                                          Optional ByVal isOverZero As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Number = False
   
   If Not isRequire Then
      If Len(pData) = 0 Then
         AccValidate_Number = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(pData) = 0 Then
      MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(pData) Then
      MsgBox GetMsg(Invalid_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If isOverZero Then
      If CDbl(pData) <= 0 Then
         MsgBox GetMsg(Invalid_Data, pCaption, " " & pCaption & " ต้องมากกว่าศูนย์"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   AccValidate_Number = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Number")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Number", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Number_FromTo(ByVal pDataFrom As String, _
                                           ByVal pDataTo As String, _
                                           Optional ByVal pCaptionFrom As String, _
                                           Optional ByVal pCaptionTo As String, _
                                           Optional ByVal isRequireFrom As Boolean, _
                                           Optional ByVal isRequireTo As Boolean, _
                                           Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle

   AccValidate_Number_FromTo = False
   
   If Len(pDataFrom) <> 0 Then
      If Not IsNumeric(pDataFrom) Then
         MsgBox GetMsg(Invalid_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
         pErrType = Enum_ErrorType.ERR_TYPE_FROM
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(pDataTo) <> 0 Then
      If Not IsNumeric(pDataTo) Then
         MsgBox GetMsg(Invalid_Data, pCaptionTo), vbExclamation, MSG_TITLE_EXCLAMATION
         pErrType = Enum_ErrorType.ERR_TYPE_TO
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not isRequireTo Then
      If Len(pDataTo) = 0 Then
         If Len(pDataFrom) = 0 And isRequireFrom Then
            MsgBox GetMsg(Missing_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
            pErrType = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
         
         AccValidate_Number_FromTo = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(pDataFrom) = 0 Then
      MsgBox GetMsg(Missing_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If Len(pDataTo) = 0 Then
      MsgBox GetMsg(Missing_Data, pCaptionTo), vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If

   If CDbl(pDataTo) < CDbl(pDataFrom) Then
      MsgBox "ข้อมูล" & pCaptionFrom & " มากกว่า " & pCaptionTo & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      pErrType = Enum_ErrorType.ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If

   AccValidate_Number_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Number_FromTo")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Number_FromTo", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_TextBox_FromTo(ByRef txtBox_FR As control, _
                                             ByRef txtBox_TO As control, _
                                             Optional ByVal pCaption_FR As String, _
                                             Optional ByVal pCaption_TO As String, _
                                             Optional ByVal bRequire_FR As Boolean, _
                                             Optional ByVal bRequire_TO As Boolean, _
                                             Optional ByVal TextBoxStyle As Enum_TextBoxStyle = TextBoxStyle_String, _
                                             Optional ByRef pErrType As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle

   AccValidate_TextBox_FromTo = False
   
   Select Case TextBoxStyle
      Case TextBoxStyle_String
         If Not AccValidate_String_FromTo(txtBox_FR.Text, txtBox_TO.Text, _
                                        pCaption_FR, pCaption_TO, _
                                        bRequire_FR, bRequire_TO) Then
            GoTo BEFORE_EXIT
         End If
         
      Case TextBoxStyle_Number
         If Not AccValidate_Number_FromTo(txtBox_FR.Text, txtBox_TO.Text, _
                                        pCaption_FR, pCaption_TO, _
                                        bRequire_FR, bRequire_TO) Then
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   If Len(txtBox_TO.Text) = 0 Then
      If Len(txtBox_FR.Text) <> 0 Then
         txtBox_TO.Text = txtBox_FR.Text
      End If
   End If
   
   AccValidate_TextBox_FromTo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_TextBox_FromTo")
   err.Raise gErrhandler.LastErrNo, "AccValidate_TextBox_FromTo", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_RevenueType(ByVal pTypeCode As String, ByVal pCaption As String, Optional ByVal isRequire As Boolean = False, Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_RevenueType = False
   
   If Not isRequire Then
      If pTypeCode = "" Then
         AccValidate_RevenueType = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pTypeCode = "" Then
      If isShowMsg Then MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(pTypeCode)) <> 3 Then
      If isShowMsg Then MsgBox GetMsg(Invalid_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
      
   AccValidate_RevenueType = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_RevenueType")
   err.Raise gErrhandler.LastErrNo, "AccValidate_RevenueType", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_RevenueType_Ex(txtYear As SmartTextBox, txtTypeCode As control, txtTypeName As SmartTextBox, ByVal pCaption As String, Optional ByVal isRequire As Boolean = False, Optional pAccId As String = "") As Boolean
On Error GoTo ErrHandle
      
   Dim sType_id As String
   Dim sType_name As String
   
   AccValidate_RevenueType_Ex = False
   
   If Not isRequire Then
      If txtTypeCode.Text = "" Then
         AccValidate_RevenueType_Ex = True
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_RevenueType(txtTypeCode.Text, pCaption, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If txtTypeName.Text = "" Then
      
      If Not GetRevenueType(txtYear.Text, txtTypeCode.Text, sType_name, sType_id, pAccId) Then
         GoTo BEFORE_EXIT
      End If
      
      txtTypeName.Text = sType_name
      txtTypeCode.tag = sType_id
   End If
   
   AccValidate_RevenueType_Ex = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_RevenueType_EX")
   err.Raise gErrhandler.LastErrNo, "AccValidate_RevenueType_EX", gErrhandler.LastErrMsg
End Function

Public Function SetCtrlProperty(ByRef ctrl As control, ByRef iTabIndex As Integer, _
                                Optional bAutoSetTabStop As Boolean = True) As Boolean
On Error GoTo ErrHandle
SetCtrlProperty = False

   ctrl.TabIndex = iTabIndex
   iTabIndex = iTabIndex + 1
   
   If TypeOf ctrl Is CommandButton Then
      If Trim$(ctrl.Caption) = "" Then
         Call LoadP2PicCalen(ctrl)
      End If
      
      ctrl.TabStop = True
   End If
   
   If Not bAutoSetTabStop Then ctrl.TabStop = True

SetCtrlProperty = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrlTabIndex_EX")
   err.Raise gErrhandler.LastErrNo, "SetCtrlTabIndex_EX", gErrhandler.LastErrMsg
End Function

Public Function SetMskEdBoxProperty(ByRef MaskEditBox As control, ByRef iTabIndex As Integer, _
                                    pMaskFormat As String, _
                                    Optional bAutoSetTabStop As Boolean = True) As Boolean
On Error GoTo ErrHandle

   If Not TypeOf MaskEditBox Is MaskEdBox Then
      Call MsgBox("Invalid Control Assigned", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   MaskEditBox.TabIndex = iTabIndex
   iTabIndex = iTabIndex + 1
   
   MaskEditBox.Mask = pMaskFormat

   MaskEditBox.TabStop = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMskEdBoxProperty")
   err.Raise gErrhandler.LastErrNo, "SetMskEdBoxProperty", gErrhandler.LastErrMsg
End Function

Public Function SetSmartTextBoxProperty(ByRef ctlSmartTextbox As control, ByRef TabIndex As Integer, _
                                       Optional ByVal bPermanetDisability As Boolean = False, _
                                       Optional ByVal txtBoxStyle As eInputStyle = eNormal, _
                                       Optional ByVal gMaxLength As Integer, _
                                       Optional ByVal TextAlignment As Enum_TextAlignment = Align_Default, _
                                       Optional ByVal NumberFormat As enum_NumberHasCommaFormat = FORMAT_10_DIGIT, _
                                       Optional ByVal maxFloatingValue As Double = CDbl(gConstFormat_16Digit), _
                                       Optional ByVal A2SpacialCurrencyNumber As Boolean = False _
                                       ) As Boolean
On Error GoTo ErrHandle
SetSmartTextBoxProperty = False

   If Not TypeOf ctlSmartTextbox Is EMS.SmartTextBox Then
      Call MsgBox("Invalid Control Assigned", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   ctlSmartTextbox.TabIndex = TabIndex
   TabIndex = TabIndex + 1
   
   If bPermanetDisability Then
      ctlSmartTextbox.DisableBackColor = &HE0E0E0
      ctlSmartTextbox.DisableForeColor = &H0&
      ctlSmartTextbox.DisableBorderColor = RGB(0, 0, 0)
      
      ctlSmartTextbox.TabStop = False
      ctlSmartTextbox.Enabled = False
   Else
      ctlSmartTextbox.DisableBackColor = &HFFFFFF
      ctlSmartTextbox.DisableForeColor = &H0&
      ctlSmartTextbox.DisableBorderColor = RGB(150, 150, 150)
      
      ctlSmartTextbox.TabStop = True
   End If
   
   Select Case txtBoxStyle
      Case eInputStyle.eNormal
         If gMaxLength <> 0 Then
            ctlSmartTextbox.MaxLength = gMaxLength
         End If
         If Not bPermanetDisability Then ctlSmartTextbox.alignment = vbLeftJustify
         ctlSmartTextbox.InputStyle = eNormal
         
      Case eInputStyle.eCurrency
         ctlSmartTextbox.InputStyle = eCurrency
         ctlSmartTextbox.MaxValue = gConstFormat_16Digit
         'ctlSmartTextbox.alignment = vbRightJustify
         
         If A2SpacialCurrencyNumber Then
            ctlSmartTextbox.TextFont.SIZE = 10
            ctlSmartTextbox.TextFont.Bold = True
         End If
      
      Case eInputStyle.eFloating
         ctlSmartTextbox.InputStyle = eFloating
         ctlSmartTextbox.MaxValue = maxFloatingValue
         'ctlSmartTextbox.alignment = vbRightJustify
         
      Case eInputStyle.eNumberHasComma
         ctlSmartTextbox.InputStyle = eNumberHasComma
         'ctlSmartTextbox.alignment = vbCenter
         
         Select Case NumberFormat
            Case FORMAT_10_DIGIT
               ctlSmartTextbox.MaxValue = gConstFormat_10
            Case FORMAT_14_DIGIT
               ctlSmartTextbox.MaxValue = gConstFormat_14
            Case FORMAT_6_DIGIT
               ctlSmartTextbox.MaxValue = gConstFormat_6
         End Select
         
         
      Case eInputStyle.eNumberOnly
         ctlSmartTextbox.InputStyle = eNumberOnly
         
         If gMaxLength = 0 Then
            'ctlSmartTextbox.alignment = vbRightJustify
            ctlSmartTextbox.MaxValue = gConstFormat_10
         Else
            'ctlSmartTextbox.alignment = vbCenter
            ctlSmartTextbox.MaxLength = gMaxLength
         End If
         
   End Select
   
   If Not TextAlignment = Align_Default Then
      ctlSmartTextbox.alignment = TextAlignment
   End If

SetSmartTextBoxProperty = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrlTabIndex_EX")
   err.Raise gErrhandler.LastErrNo, "SetCtrlTabIndex_EX", gErrhandler.LastErrMsg
End Function

Public Sub ResetControlProperty(frm As Form)
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In frm
      If TypeOf obj Is SmartTextBox Then
         obj.InputStyle = eNormal
         obj.MaxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
         obj.Locked = False
         obj.BackColor = &HFFFFFF
         obj.ForeColor = &H0&
         obj.DisableBackColor = &HE0E0E0
         obj.DisableForeColor = &H0&
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is OptionButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboSelect Then
         obj.TabStop = True
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ResetControlProperty")
   err.Raise gErrhandler.LastErrNo, "ResetControlProperty", gErrhandler.LastErrMsg
End Sub

Public Function ChkSetFocus(ctrl As control) As Boolean
On Error GoTo ErrHandle
   ChkSetFocus = ctrl.Enabled And ctrl.Visible
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkSetFocus")
   err.Raise gErrhandler.LastErrNo, "ChkSetFocus", gErrhandler.LastErrMsg
End Function

Public Sub SetEnabledTextBox(ByRef ctrlSmartTextBox As control, ByVal bEnabled As Boolean)
On Error GoTo ErrHandle

   ctrlSmartTextBox.Enabled = bEnabled
   ctrlSmartTextBox.TabStop = bEnabled

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabledTextBox")
   err.Raise gErrhandler.LastErrNo, "SetEnabledTextBox", gErrhandler.LastErrMsg
End Sub

Public Function ChkSameCondition(pData1 As Variant, pData1_True_Condition As Variant _
                                                   , pData1_False_Condition As Variant _
                                 , pData2 As Variant, pData2_True_Condition As Variant _
                                                   , pData2_False_Condition As Variant) As Boolean
On Error GoTo ErrHandle
   
   If pData1 = pData1_True_Condition And pData2 = pData2_True_Condition Then
      ChkSameCondition = True
   ElseIf pData1 = pData1_False_Condition And pData2 = pData2_False_Condition Then
      ChkSameCondition = True
   Else
      ChkSameCondition = False
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SameCondition")
   err.Raise gErrhandler.LastErrNo, "SameCondition", gErrhandler.LastErrMsg
End Function

Public Function Format_CardID(pCardID As String) As String
On Error GoTo ErrHandle
   
   If Len(pCardID) <> 13 Then GoTo BEFORE_EXIT

   Format_CardID = Left$(pCardID, 1) & "-" & Mid$(pCardID, 2, 4) & "-" & Mid$(pCardID, 6, 5) & "-" & Mid$(pCardID, 11, 2) & "-" & Right$(pCardID, 1)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_CardId")
   err.Raise gErrhandler.LastErrNo, "Format_CardId", gErrhandler.LastErrMsg
End Function

Public Function UnFormat_CardID(pCardID As String) As String
On Error GoTo ErrHandle
   
   Dim strTmp As String
   
   If pCardID = gConstCardIDFormat Then GoTo BEFORE_EXIT
   
   strTmp = Replace(pCardID, "-", "")
   If Len(strTmp) <> 13 Then GoTo BEFORE_EXIT

   UnFormat_CardID = strTmp
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnFormat_CardID")
   err.Raise gErrhandler.LastErrNo, "UnFormat_CardID", gErrhandler.LastErrMsg
End Function

Public Function GetDataSinglePipe(value As String) As String
On Error GoTo ErrHandle
   
   GetDataSinglePipe = Replace$(value, "|", "")
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataSinglePipe")
   err.Raise gErrhandler.LastErrNo, "GetDataSinglePipe", gErrhandler.LastErrMsg
End Function

Public Function SetFormCaption(pTitleName As String, pScreenID As String)
On Error GoTo ErrHandle

   SetFormCaption = pTitleName & Space(1) & "[" & pScreenID & "]"

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormCaption")
   err.Raise gErrhandler.LastErrNo, "SetFormCaption", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_Renter_FromTo_ex(cboRenterType As ComboBox, txtRenterCodeFrom As control, _
                                       txtRenterCodeTo As control, _
                                       txtRenterNameFrom As control, txtRenterNameTo As control, ByVal pCaptionFrom As String, ByVal pCaptionTo As String, _
                                       Optional ByRef pClsRenter As clsRenter = Nothing, _
                                       Optional ByRef enumErr As Enum_ErrorType, _
                                       Optional ByVal isRequireFrom As Boolean = False, _
                                       Optional ByVal isRequireTo As Boolean = False, _
                                       Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   AccValidate_Renter_FromTo_ex = False
   
   If Not AccValidate_Renter_Ex(cboRenterType, txtRenterCodeFrom, txtRenterNameFrom, pCaptionFrom, pClsRenter, , isRequireFrom) Then
      enumErr = ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If txtRenterCodeFrom.Text <> "" And txtRenterCodeTo.Text = "" Then
      txtRenterCodeTo.Text = txtRenterCodeFrom.Text
   End If
   
   If Not AccValidate_Renter_Ex(cboRenterType, txtRenterCodeTo, txtRenterNameTo, pCaptionTo, pClsRenter, , isRequireTo) Then
      enumErr = ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtRenterCodeFrom, txtRenterCodeTo, pCaptionFrom, pCaptionTo, isRequireFrom, isRequireTo, TextBoxStyle_String, enumErr) Then
      GoTo BEFORE_EXIT
   End If
   
   AccValidate_Renter_FromTo_ex = True
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_Renter_FromTo_ex")
   err.Raise gErrhandler.LastErrNo, "AccValidate_Renter_FromTo_ex", gErrhandler.LastErrMsg
End Function

Public Function accValidate_MonthYear(cboMonth As ComboBox, txtYear As control, ByVal pCaption As String, Optional ByVal isRequire As Boolean = False) As Boolean
On Error GoTo ErrHandle

   accValidate_MonthYear = False
   
   Dim intPlusSpace As Integer
   
   If cboMonth.List(0) = "" Then
      intPlusSpace = 0
   Else
      intPlusSpace = 1
   End If
   
   If (cboMonth.listindex + intPlusSpace) < 1 And txtYear.Text = "" Then
      If Not isRequire Then
         accValidate_MonthYear = True
         GoTo BEFORE_EXIT
      Else
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   If (cboMonth.listindex + intPlusSpace) < 1 And txtYear.Text <> "" Then
      MsgBox "ข้อมูล " & pCaption & " ไม่ถูกต้อง กรุณาระบุข้อมูลเดือน", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If (cboMonth.listindex + intPlusSpace) > 0 And txtYear.Text = "" Then
      MsgBox "ข้อมูล " & pCaption & " ไม่ถูกต้อง กรุณาระบุข้อมูลปี", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtYear.Text, "ปี", 4, 4, isRequire) Then
      GoTo BEFORE_EXIT
   End If
   
   accValidate_MonthYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "accValidate_MonthYear")
   err.Raise gErrhandler.LastErrNo, "accValidate_MonthYear", gErrhandler.LastErrMsg
End Function

Public Function accValidate_MonthYear_InBudgetYear(cboMonth As ComboBox, txtYear As control, txtBudgetYear As control, pCaption As String, Optional ByVal isRequire As Boolean = False) As Boolean
On Error GoTo ErrHandle

   accValidate_MonthYear_InBudgetYear = False
   
   Dim intPlusSpace As Integer
   
   If cboMonth.List(0) = "" Then
      intPlusSpace = 0
   Else
      intPlusSpace = 1
   End If
   
   If Not accValidate_MonthYear(cboMonth, txtYear, pCaption, isRequire) Then
      GoTo BEFORE_EXIT
   End If
   
   If (cboMonth.listindex + intPlusSpace) < 1 And txtYear.Text = "" Then
      If Not isRequire Then
         accValidate_MonthYear_InBudgetYear = True
         GoTo BEFORE_EXIT
      Else
         MsgBox GetMsg(Missing_Data, pCaption), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If

   If (cboMonth.listindex + intPlusSpace) > 0 And (cboMonth.listindex + intPlusSpace) < 4 Then
      If Val(txtYear.Text) <> (Val(txtBudgetYear.Text) - 1) Then
         MsgBox "ข้อมูล " & pCaption & "ไม่อยู่ในปีงบประมาณที่ระบุ โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   Else
      If Val(txtYear.Text) <> Val(txtBudgetYear.Text) Then
         MsgBox "ข้อมูล " & pCaption & "ไม่อยู่ในปีงบประมาณที่ระบุ โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   
   accValidate_MonthYear_InBudgetYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "accValidate_MonthYear_InBudgetYear")
   err.Raise gErrhandler.LastErrNo, "accValidate_MonthYear_InBudgetYear", gErrhandler.LastErrMsg
End Function

Public Function accValidate_MonthYear_InBudgetYear_FromTo_Ex(cboMonthFrom As ComboBox, txtYearFrom As control, cboMonthTo As ComboBox, txtYearTo As control, _
                                                                                                                        txtBudgetYear As control, pCaptionFrom As String, pCaptionTo As String, _
                                                                                                                        Optional ByVal isRequire As Boolean = False, Optional ByRef enumErr As Enum_ErrorType) As Boolean
On Error GoTo ErrHandle

   accValidate_MonthYear_InBudgetYear_FromTo_Ex = False
   
   Dim intPlusSpaceFrom As Integer
   Dim intPlusSpaceTo As Integer
   
   If cboMonthFrom.List(0) = "" Then
      intPlusSpaceFrom = 0
   Else
      intPlusSpaceFrom = 1
   End If
   
   If cboMonthTo.List(0) = "" Then
      intPlusSpaceTo = 0
   Else
      intPlusSpaceTo = 1
   End If
   
   If (cboMonthTo.listindex + intPlusSpaceTo) > 0 And (cboMonthFrom.listindex + intPlusSpaceFrom) < 1 Then
      MsgBox GetMsg(Missing_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
      enumErr = ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If Not accValidate_MonthYear_InBudgetYear(cboMonthFrom, txtYearFrom, txtBudgetYear, pCaptionFrom, isRequire) Then
      enumErr = ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If Not accValidate_MonthYear_InBudgetYear(cboMonthTo, txtYearTo, txtBudgetYear, pCaptionTo, isRequire) Then
      enumErr = ERR_TYPE_TO
      GoTo BEFORE_EXIT
   End If
   
   If (cboMonthFrom.listindex + intPlusSpaceFrom) > -1 And (cboMonthTo.listindex + intPlusSpaceTo) < 1 Then
      cboMonthTo.listindex = cboMonthFrom.listindex
      txtYearTo.Text = txtYearFrom.Text
   End If
   
   If (cboMonthFrom.listindex + intPlusSpaceFrom) > (cboMonthTo.listindex + intPlusSpaceTo) Then
      enumErr = ERR_TYPE_FROM
      MsgBox "ข้อมูลไม่ถูกต้อง ข้อมูล " & pCaptionFrom & " มากกว่า " & pCaptionTo & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   accValidate_MonthYear_InBudgetYear_FromTo_Ex = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "accValidate_MonthYear_InBudgetYear_FromTo_Ex")
   err.Raise gErrhandler.LastErrNo, "accValidate_MonthYear_InBudgetYear_FromTo_Ex", gErrhandler.LastErrMsg
End Function

Public Function AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear(cboMonthFrom As ComboBox, cboMonthTo As ComboBox, _
                                                                                                                        txtBudgetYear As control, pCaptionFrom As String, pCaptionTo As String, _
                                                                                                                        Optional ByVal isRequire As Boolean = False, Optional ByRef enumErr As Enum_ErrorType, Optional ByVal isIgnoreValidateBudgetYear As Boolean) As Boolean
On Error GoTo ErrHandle

   AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear = False
   
   Dim intPlusSpaceFrom As Integer
   Dim intPlusSpaceTo As Integer
   
   If cboMonthFrom.List(0) = "" Then
      intPlusSpaceFrom = 0
   Else
      intPlusSpaceFrom = 1
   End If
   
   If cboMonthTo.List(0) = "" Then
      intPlusSpaceTo = 0
   Else
      intPlusSpaceTo = 1
   End If
   
   If (cboMonthTo.listindex + intPlusSpaceTo) > 0 And (cboMonthFrom.listindex + intPlusSpaceFrom) < 1 Then
      MsgBox GetMsg(Missing_Data, pCaptionFrom), vbExclamation, MSG_TITLE_EXCLAMATION
      enumErr = ERR_TYPE_FROM
      GoTo BEFORE_EXIT
   End If
   
   If (cboMonthFrom.listindex + intPlusSpaceFrom) > 0 And (cboMonthTo.listindex + intPlusSpaceTo) < 1 Then
      cboMonthTo.listindex = cboMonthFrom.listindex
   End If
   
   If (cboMonthFrom.listindex + intPlusSpaceFrom) > (cboMonthTo.listindex + intPlusSpaceTo) Then
      enumErr = ERR_TYPE_FROM
      MsgBox "ข้อมูลไม่ถูกต้อง ข้อมูล " & pCaptionFrom & " มากกว่า " & pCaptionTo & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear")
   err.Raise gErrhandler.LastErrNo, "AccValidate_BudgetMonth_FromTo_WithSingleBudgetYear", gErrhandler.LastErrMsg
End Function

Public Function StrToDbl(sData As String, Optional pDigit As Long = 2) As Double
On Error GoTo ErrHandle
   
   StrToDbl = CDbl(Unformat_Money(sData, pDigit))
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "StrToDbl")
   err.Raise gErrhandler.LastErrNo, "StrToDbl", gErrhandler.LastErrMsg
End Function

Public Function GetCondition(pData As Variant, pTrueVal As Variant, pFalseVal As Variant _
                            , pRetTrueVal As Variant, pRetFalseVal As Variant) As Variant
On Error GoTo ErrHandle

   If pData = pTrueVal Then
      GetCondition = pRetTrueVal
   ElseIf pData = pFalseVal Then
      GetCondition = pRetFalseVal
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCondition")
   err.Raise gErrhandler.LastErrNo, "GetCondition", gErrhandler.LastErrMsg
End Function

Public Function CopyCombo(cboFr As ComboBox, cboTo As ComboBox)
On Error GoTo ErrHandle
Dim i As Long
   
   cboTo.Clear
   For i = 0 To cboFr.ListCount - 1
      cboTo.AddItem (cboFr.List(i))
   Next i
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CopyCombo")
   err.Raise gErrhandler.LastErrNo, "CopyCombo", gErrhandler.LastErrMsg
End Function

Public Function Format_Money2(sData As String, Optional ByVal digit As Integer = 2, Optional ByVal isRequireComma As Boolean = True, Optional ByVal isAccFormat As Boolean = True, Optional ByVal nullValueIs As String = "") As String
On Error GoTo ErrHandle
   
   If UnFormat_Number(sData) = 0 Or sData = "" Then
      Format_Money2 = IIf(isAccFormat, "", nullValueIs)
   ElseIf CDbl(UnFormat_Number(sData)) < 0 Then
      Format_Money2 = IIf(isAccFormat, "(", "") & Format_Number(CDbl(UnFormat_Number(sData)) * IIf(isAccFormat, -1, 1), digit, isRequireComma) & IIf(isAccFormat, ")", "")
   Else
      Format_Money2 = Format_Number(sData, digit, isRequireComma)
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Money")
   err.Raise gErrhandler.LastErrNo, "Format_Money", gErrhandler.LastErrMsg
End Function

Public Function GetF102StatusDesc(ByVal pStatus As String, ByVal pOfficeMatReqDesc As String, Optional pFlagPartialRec As String = FLAG_N, Optional pFlagCancelRec As String = FLAG_N) As String
On Error GoTo ErrHandle
   
   Select Case pStatus
      Case F102_STATUS_OPEN
         GetF102StatusDesc = F102_STATUS_OPEN_DESC
         
      Case F102_STATUS_APPROVE
         If pFlagPartialRec = FLAG_Y Then
               GetF102StatusDesc = F102_STATUS_APPROVE_DESC & " (ได้รับพัสดุบางส่วน)"
         Else
               GetF102StatusDesc = F102_STATUS_APPROVE_DESC
         End If
         
      Case F102_STATUS_PROCUMENT
         If pFlagPartialRec = FLAG_Y Then
            GetF102StatusDesc = F102_STATUS_PROCUMENT_DESC & " (" & pOfficeMatReqDesc & ", ได้รับพัสดุบางส่วน)"
         Else
            GetF102StatusDesc = F102_STATUS_PROCUMENT_DESC & " (" & pOfficeMatReqDesc & ")"
         End If
         
      Case F102_STATUS_CLOSE
         If pFlagPartialRec = FLAG_Y Then
            If pFlagCancelRec = FLAG_CANCEL_REC_PARTIAL Then
               GetF102StatusDesc = F102_STATUS_CLOSE_DESC & " (ได้รับพัสดุบางส่วน)"
            Else
               GetF102StatusDesc = F102_STATUS_CLOSE_DESC
            End If
         Else
            GetF102StatusDesc = F102_STATUS_CLOSE_DESC
         End If
      Case F102_STATUS_CANCEL
         If pFlagCancelRec = FLAG_CANCEL_PURCHASE Then
            GetF102StatusDesc = F102_STATUS_PURCHASE_CANCEL_DESC
         Else
            GetF102StatusDesc = F102_STATUS_PURCHASE_CANCEL_DESC
         End If
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF102StatusDesc")
   err.Raise gErrhandler.LastErrNo, "GetF102StatusDesc", gErrhandler.LastErrMsg
End Function

Public Sub AccLstOfficerComboSelect(cbs As ComboSelect, Optional bTypeG As Boolean = True, _
                                 Optional bTypeC As Boolean = True, Optional bTypeE As Boolean = True, _
                                 Optional bTypeT As Boolean = True, Optional sORG_ID As String = "")
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim cls As clsPipeData
   Dim Rowcount As Long
   Dim colCount As Long
   Dim pData() As String
   Dim i As Long
   lngSin = gSaSc.SASDAlloc
   
   If sORG_ID = "" Then sORG_ID = gUser.ORG_ID
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstOfficer", lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, , "รายชื่อเจ้าหน้าที่") Then
      GoTo BEFORE_EXIT
   End If
   
   
   
   
   Rowcount = Val(gSaSc.SASDGetValue(lngSout, "ROW_COUNT"))
   colCount = Val(gSaSc.SASDGetValue(lngSout, "COL_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, Rowcount, colCount, lngSout) Then GoTo BEFORE_EXIT
   
   
   Call cls.SetValue(0, "FIRST_NAME")
   Call cls.SetValue(1, "LAST_NAME")
   Call cls.SetValue(2, "TITLE_NAME")
   Call cls.SetValue(3, "POS_NAME")
   Call cls.SetValue(4, "CARD_ID")
   Call cls.SetValue(5, "STATUS")
   Call cls.SetValue(6, "OFFICER_TYPE")
   cbs.Clear
   cbs.LockLevel = cbsFull
   For i = 0 To Rowcount - 1
      ReDim pData(0 To colCount) As String
      
      pData(0) = cls.GetValue(0)
      pData(1) = cls.GetValue(1)
      pData(2) = cls.GetValue(2)
      pData(3) = cls.GetValue(3)
      pData(4) = cls.GetValue(4)
      pData(5) = cls.GetValue(5)
      pData(6) = cls.GetValue(6)
      With cbs
      
         If pData(5) = "Y" Then
            
            Select Case pData(6)
               Case "G": If Not bTypeG Then GoTo NEXT_LOOP
               Case "C": If Not bTypeC Then GoTo NEXT_LOOP
               Case "E": If Not bTypeE Then GoTo NEXT_LOOP
               Case "T": If Not bTypeT Then GoTo NEXT_LOOP
            End Select
            
            .AddItemData FormatFullName(pData(2), pData(0), pData(1)), pData(3), pData(4)

         End If
         
      End With
NEXT_LOOP:
   Next i
  
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Set cls = Nothing
   Exit Sub
ErrHandle:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "AccLstOfficerComboSelect")
   err.Raise gErrhandler.LastErrNo, "AccLstOfficerComboSelect", gErrhandler.LastErrMsg
End Sub

Public Function CheckNotExceedPage(mVSP As SVSP, mTextHeight As Double) As Boolean
On Error GoTo ErrHandle
   
   CheckNotExceedPage = False
   
   With mVSP
      
      If .currentY + mTextHeight > .PageHeightBeforeNewPage Then
         GoTo BEFORE_EXIT
      End If
      
   End With
   
   CheckNotExceedPage = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckExceedPage")
   err.Raise gErrhandler.LastErrNo, "CheckExceedPage", gErrhandler.LastErrMsg
End Function

Public Function AccConcatAddress(pAddrNo As String, pAddrMoo As String, pAddrBuilding As String, pAddrRoad As String, pAddrTumbon As String, pAddrAmphur As String, pAddrPostCode As String, pPrvCode As String, pPrvName As String, enAddress As Enum_Address) As String
On Error GoTo ErrHandle
   
   Dim strAddress As String
   Dim strAddrNo As String
   Dim strAddrMoo As String
   Dim strAddrBuilding As String
   Dim strAddrRoad As String
   Dim strAddrTumbon As String
   Dim strAddrAmphur As String
   Dim strAddrPostCode As String
   Dim strProvinceCode As String
   Dim strProvinceName As String
   
   strAddrNo = pAddrNo
   strAddrMoo = pAddrMoo
   strAddrBuilding = pAddrBuilding
   strAddrRoad = pAddrRoad
   strAddrTumbon = pAddrTumbon
   strAddrAmphur = pAddrAmphur
   strAddrPostCode = pAddrPostCode
   strProvinceCode = pPrvCode
   strProvinceName = pPrvName
   
   If enAddress = FULL_ADDRESS Then
      strAddress = IIf(strAddrNo <> "", "เลขที่ " & strAddrNo, "") _
      & IIf(strAddrMoo <> "", " หมู่ " & strAddrMoo, "") _
      & IIf(strAddrBuilding <> "", " อาคาร" & strAddrBuilding, "") _
      & IIf(strAddrRoad <> "", " ถนน" & strAddrRoad, "")
      
      If strProvinceCode = PROVINCE_CODE_BANGKOK Then
         strAddress = strAddress _
         & IIf(strAddrTumbon <> "", " แขวง" & strAddrTumbon, "") _
         & IIf(strAddrAmphur <> "", " เขต" & strAddrAmphur, "") _
         & IIf(strProvinceName <> "", " " & strProvinceName, "")
      Else
         strAddress = strAddress _
         & IIf(strAddrTumbon <> "", " ตำบล" & strAddrTumbon, "") _
         & IIf(strAddrAmphur <> "", " อำเภอ" & strAddrAmphur, "") _
         & IIf(strProvinceName <> "", " จังหวัด " & strProvinceName, "")
      End If
   ElseIf enAddress = ABBR_ADDRESS Then
      strAddress = IIf(strAddrNo <> "", "เลขที่ " & strAddrNo, "") _
      & IIf(strAddrMoo <> "", " ม." & strAddrMoo, "") _
      & IIf(strAddrBuilding <> "", " อาคาร" & strAddrBuilding, "") _
      & IIf(strAddrRoad <> "", " ถ." & strAddrRoad, "")
      
      If strProvinceCode = PROVINCE_CODE_BANGKOK Then
         strAddress = strAddress _
         & IIf(strAddrTumbon <> "", " แขวง" & strAddrTumbon, "") _
         & IIf(strAddrAmphur <> "", " เขต" & strAddrAmphur, "") _
         & IIf(strProvinceName <> "", " " & strProvinceName, "")
      Else
         strAddress = strAddress _
         & IIf(strAddrTumbon <> "", " ต." & strAddrTumbon, "") _
         & IIf(strAddrAmphur <> "", " อ." & strAddrAmphur, "") _
         & IIf(strProvinceName <> "", " จ." & strProvinceName, "")
      End If
   End If
   
   strAddress = strAddress & IIf(strAddrPostCode <> "", " " & strAddrPostCode, "")
   
   AccConcatAddress = strAddress
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AccConcatAddress")
   err.Raise gErrhandler.LastErrNo, "AccConcatAddress", gErrhandler.LastErrMsg
End Function

Public Sub ChkUatMode()
On Error GoTo ErrHandle
   
   #If UAT_MODE = 1 Then
      frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_UAT, vbResBitmap)
   #Else
      frmMain.ImgLogo.Picture = LoadResPicture(PICTURE_F, vbResBitmap)
   #End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkUatMode")
   err.Raise gErrhandler.LastErrNo, "ChkUatMode", gErrhandler.LastErrMsg
End Sub


Public Sub LstChequePayeeComboSelect(cbs As ComboSelect, ByRef sORG_ID As String)
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim i As Long
   Dim sServiceName As String
   Dim sData As String
   Dim sRet_Msg As String
   Dim sRowCount As String
   Dim lRowcount As Long
   Dim lColCount As Long
   
   Dim out_FIRST_NAME As String
   Dim out_LAST_NAME As String
   Dim out_TITLE_NAME As String
   Dim out_POSITION As String
   Dim out_CARD_ID As String
   Dim out_status As String
   
   Dim temp_FIRST_NAME As String
   Dim temp_LAST_NAME As String
   Dim temp_TITLE_NAME As String
   Dim temp_POSITION As String
   Dim temp_CARD_ID As String
   Dim temp_Status As String
   
   Dim lng_FIRST_NAME As Long
   Dim lng_LAST_NAME As Long
   Dim lng_TITLE_NAME As Long
   Dim lng_POSITION As Long
   Dim lng_CARD_ID As Long
   Dim lng_STATUS As Long
   
   Dim blnEOF As Boolean
   Dim cls As clsPipeData
   Dim sPayee As String

'************* CHEQUE PAYEE ****************
   sServiceName = "A3_LstChequePayee"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
      sRet_Msg = gSaSc.SASDGetValue(lngSout, "RET_MSG")
      lRowcount = Val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
      lColCount = Val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
      Set cls = New clsPipeData
      
      With cls
         If Not .Init(gSaSc, ColumnPipe, lRowcount, lColCount, lngSout) Then
            GoTo BEFORE_EXIT
         End If
         
         Call .SetValue(0, "PAYEE")
         
         For i = 1 To lRowcount
            sPayee = .GetValue(0)
            
            If i = 1 Then
               Call cbs.AddItemData(sPayee)
            End If
         Next i
      End With
   End If

'************* OFFICER ****************
   sServiceName = "E1_LstOfficer"
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSaSc.SASDGetValue(lngSout, "RET_CODE")
   sRet_Msg = gSaSc.SASDGetValue(lngSout, "RET_MSG")
   sRowCount = gSaSc.SASDGetValue(lngSout, "ROW_COUNT")
   out_FIRST_NAME = gSaSc.SASDGetValue(lngSout, "FIRST_NAME")
   out_LAST_NAME = gSaSc.SASDGetValue(lngSout, "LAST_NAME")
   out_TITLE_NAME = gSaSc.SASDGetValue(lngSout, "TITLE_NAME")
   out_POSITION = gSaSc.SASDGetValue(lngSout, "POS_NAME")
   out_CARD_ID = gSaSc.SASDGetValue(lngSout, "CARD_ID")
   out_status = gSaSc.SASDGetValue(lngSout, "STATUS")
   lng_STATUS = 1
   lng_FIRST_NAME = 1
   lng_LAST_NAME = 1
   lng_TITLE_NAME = 1
   lng_POSITION = 1
   lng_CARD_ID = 1
   lRowcount = Val(sRowCount)
   
   If lRowcount > 0 Then
      For i = 0 To lRowcount - 1
         temp_FIRST_NAME = Trim$(GetParam(out_FIRST_NAME, lng_FIRST_NAME, blnEOF))
         temp_LAST_NAME = Trim$(GetParam(out_LAST_NAME, lng_LAST_NAME, blnEOF))
         temp_TITLE_NAME = Trim$(GetParam(out_TITLE_NAME, lng_TITLE_NAME, blnEOF))
         temp_POSITION = Trim$(GetParam(out_POSITION, lng_POSITION, blnEOF))
         temp_CARD_ID = Trim$(GetParam(out_CARD_ID, lng_CARD_ID, blnEOF))
         temp_Status = Trim$(GetParam(out_status, lng_STATUS, blnEOF))
         With cbs
            If temp_Status = "Y" Then .AddItemData FormatFullName(temp_TITLE_NAME, temp_FIRST_NAME, temp_LAST_NAME), temp_POSITION, temp_CARD_ID
         End With
      Next i
   End If

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LstOfficerComboSelect")
   err.Raise gErrhandler.LastErrNo, "LstOfficerComboSelect", gErrhandler.LastErrMsg
End Sub

Public Sub SetDefaultUserOrg(ByRef pMskOrg As MaskEdBox, ByRef pTxtOrgName As SmartTextBox, Optional ByRef pClsOrg As clsOrg = Nothing, Optional ByVal pSetOrgIdToMskTag As Boolean = True)
On Error GoTo ErrHandle
   If pClsOrg Is Nothing Then
      Set pClsOrg = New clsOrg
   End If
   pClsOrg.ORG_ID = gUser.ORG_ID
   pClsOrg.org_fullcode = Format_Org(gUser.org_fullcode)
   pClsOrg.org_name = gUser.org_name
   pMskOrg.Text = pClsOrg.org_fullcode
   pTxtOrgName.Text = pClsOrg.org_name
   If pSetOrgIdToMskTag Then
      pMskOrg.tag = pClsOrg.ORG_ID
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultUserOrg")
   err.Raise gErrhandler.LastErrNo, "SetDefaultUserOrg", gErrhandler.LastErrMsg
End Sub

Public Function FormatDocNoWithPayPeriodNo(pDocNo As String, pPayPeriodNo As String) As String
On Error GoTo ErrHandle

   If Len(Trim$(pPayPeriodNo)) > 0 Then
      FormatDocNoWithPayPeriodNo = pDocNo & " (งวดที่ " & pPayPeriodNo & ")"
   Else
      FormatDocNoWithPayPeriodNo = pDocNo
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FormatDocNoWithPayPeriodNo")
   err.Raise gErrhandler.LastErrNo, "SetDefaultUserOrg", gErrhandler.LastErrMsg
End Function

Public Function DecodeSEQNo(ByVal pSeqNo As String) As String
On Error GoTo ErrHandle
Dim lngSeqNo As Long

   If Len(Trim$(pSeqNo)) = 0 Then GoTo BEFORE_EXIT

   lngSeqNo = Val(pSeqNo)
   If lngSeqNo < 4 Then
      lngSeqNo = lngSeqNo + 9
   ElseIf lngSeqNo >= 4 And lngSeqNo <= 12 Then
      lngSeqNo = lngSeqNo - 3
   Else
      GoTo BEFORE_EXIT
   End If
   
   DecodeSEQNo = pSeqNo & " - " & modDate.LongMonthTH(lngSeqNo)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeSEQNo")
   err.Raise gErrhandler.LastErrNo, "SetDefaultUserOrg", gErrhandler.LastErrMsg
End Function

'/* Utilities for Yearly Budget Transfering */
'-------------------- ABOUT EXPENSE ---------------------
Public Function UpdateYearlyExpAmount(ByVal pBudgetYear As String, ByVal pExpID As String, ByRef oAmount As String) As Boolean
   On Error GoTo ErrHandle

   Dim i As Long, j As Long, lngSin As Long, lngSout As Long, lngRowCount As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim clspdat As clsPipeData
   
   strServiceName = "A1_LstYearlyExpenseMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXP_ID", pExpID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   lngRowCount = Val(SASDGetValue(gSaSc, lngSout, row_count))
   
   Set clspdat = New clsPipeData
   ReDim pData(EXP_COL.C_COUNT) As String
      
   With clspdat
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, EXP_COL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
         
      Call .SetValue(EXP_COL.C_EXP_ID, "EXP_ID")
      Call .SetValue(EXP_COL.C_EXP_NAME, "EXP_NAME")
      Call .SetValue(EXP_COL.C_BUDGET_AMT, "BUDGET_AMT")
      
      For i = 1 To lngRowCount
         pData(EXP_COL.C_EXP_ID) = .GetValue(EXP_COL.C_EXP_ID)
         pData(EXP_COL.C_EXP_NAME) = .GetValue(EXP_COL.C_EXP_NAME)
         pData(EXP_COL.C_BUDGET_AMT) = .GetValue(EXP_COL.C_BUDGET_AMT)
         
         oAmount = pData(EXP_COL.C_BUDGET_AMT)
      Next i
   End With
   
   UpdateYearlyExpAmount = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateYearlyExpAmount")
   err.Raise gErrhandler.LastErrNo, "UpdateYearlyExpAmount", gErrhandler.LastErrMsg
End Function

Public Function LoadYearlyExpenses(ByVal pBudgetYear As String, ByRef pMCGAExpense As CgrdArray) As Boolean
On Error GoTo ErrHandle

Dim i As Long, j As Long, lngSin As Long, lngSout As Long, lngRowCount As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim clspdat As clsPipeData
   
   strServiceName = "A1_LstYearlyExpenseMoney"

   LoadYearlyExpenses = False

   If pMCGAExpense Is Nothing Then

      lngSin = gSaSc.SASDAlloc
      If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   
      If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
      lngRowCount = Val(SASDGetValue(gSaSc, lngSout, row_count))
   
      Set clspdat = New clsPipeData
      Set pMCGAExpense = New CgrdArray
      Call pMCGAExpense.Init(EXP_COL.C_COUNT)
      ReDim pData(EXP_COL.C_COUNT) As String
      
      With clspdat
         If Not .Init(gSaSc, ColumnPipe, lngRowCount, EXP_COL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
         
         Call .SetValue(EXP_COL.C_EXP_ID, "EXP_ID")
         Call .SetValue(EXP_COL.C_EXP_NAME, "EXP_NAME")
         Call .SetValue(EXP_COL.C_BUDGET_AMT, "BUDGET_AMT")
         
         For i = 1 To lngRowCount
            pData(EXP_COL.C_EXP_ID) = .GetValue(EXP_COL.C_EXP_ID)
            pData(EXP_COL.C_EXP_NAME) = .GetValue(EXP_COL.C_EXP_NAME)
            pData(EXP_COL.C_BUDGET_AMT) = .GetValue(EXP_COL.C_BUDGET_AMT)
            
            pMCGAExpense.Add pData
         Next i
      End With
   End If
   
   LoadYearlyExpenses = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadYearlyExpenses")
   err.Raise gErrhandler.LastErrNo, "LoadYearlyExpenses", gErrhandler.LastErrMsg
End Function

Public Function LoadYearlyExpenseCombo(ByVal MCGAExpense As CgrdArray, ByRef cbo As ComboSelect, Optional hasFreeItem As Boolean = False) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   
   LoadYearlyExpenseCombo = False
   
   cbo.ClearItems
   
   If Not MCGAExpense Is Nothing Then
      For i = 1 To MCGAExpense.ItemCount
         Call cbo.AddItemData(MCGAExpense(i, EXP_COL.C_EXP_NAME), , , IIf(hasFreeItem, i + 1, i))
      Next i
   End If
   
   LoadYearlyExpenseCombo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadExpense")
   err.Raise gErrhandler.LastErrNo, "LoadExpense", gErrhandler.LastErrMsg
End Function


