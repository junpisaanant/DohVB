VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF106"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF106"
Private Const SCREEN_ID = "EMSF106"
Private Const TITLE_NAME = "ส่วนบริหารเครื่องจักรกล สำนักเครื่องกลและสื่อสาร"
Private Const TITLE_NAME_2 = "รายงานการต่ออายุภาษีเครื่องจักรกล  ปี"

Private Const C_ORIENTATION = orLandscape
Private Const CONST_COL_SYMBOL = "|"
Private Const CONST_ROW_SYMBOL = ";"
Private Const CONST_COL_SYMBOL2 = "`"
Private Const CONST_ROW_SYMBOL2 = "~"

Private Const C_HEAD_FILE_FORMAT As String = "<25|^50|>25;"

Private Const COLUMN_FORMAT  As String = "^7|^15|^12|^13|^15|^13|^15|^!10;"
Private Const DETAIL_FORMAT  As String = "^7|^15|^12|^13|<15|^13|<15|^10;"

Private Const CONST_COL_COUNT = 25

Private Enum COL
   ORDER_NO = 0
   DOH_NO
   License_Num
   OWNER_ORG_CODE
   Reg_Status
   REG_REASON_NAME
   Reg_Exp_Date
   
   DOH_ID
   Old_Reg_Status
   Reg_Reason_Code
   Old_Reg_Reason_Code
   Old_Reg_Exp_Date
   OWNER_ORG_NAME
   RENT_ORG_CODE
   RENT_ORG_NAME
   EQ_STATUS
   EQ_STATUS_NAME
   EQ_REG_ID
   BUDGET_YEAR
   Upd_Equip_Status
   doc_date
   Create_User
   Create_DateTime
   Update_User
   Update_DateTime
End Enum
Private mCOL_SYMBOL As String
Private mROW_SYMBOL As String

Private mArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private mFlagSortItem As Boolean
Dim pData() As String
Dim Tot_Sum() As Long
Dim mStartYHeader As Double
Dim flaglastrec As Boolean

Private Property Set clsReport_CGridArray(RHS As CgrdArray)

End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Set mArray = New CgrdArray
   If Not Operate(Errcode) Then
      Previews = False
   Else
      Previews = True
   End If

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim pCol() As Long
      Operate = False
      
      Dim arrRow() As String
      Dim arrCol() As String
      Dim Tmp1 As String
      Dim Tmp2 As String
      Dim Tmp3 As String
      Dim Tmp4 As String
      Dim Tmp5 As String
      Dim Tmp6 As String
      Dim Tmp7 As String
      Dim Tmp8 As String
      If Not GetData(Errcode) Then Exit Function
      
      With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .StartDoc
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      flaglastrec = False

      

      For i = 1 To mArray.ItemCount
      mCOL_SYMBOL = CONST_COL_SYMBOL
      mROW_SYMBOL = CONST_ROW_SYMBOL
            
      Tmp1 = mArray(i, COL.ORDER_NO)
      Tmp2 = mArray(i, COL.DOH_NO)
      Tmp3 = mArray(i, COL.License_Num)
      Tmp4 = mArray(i, COL.OWNER_ORG_CODE)
      Tmp5 = mArray(i, COL.OWNER_ORG_NAME)
      Tmp6 = mArray(i, COL.Reg_Status)
      Tmp7 = mArray(i, COL.REG_REASON_NAME)
      Tmp8 = mArray(i, COL.Reg_Exp_Date)
      
         strprint = mArray(i, COL.ORDER_NO) & mCOL_SYMBOL & _
              mArray(i, COL.DOH_NO) & mCOL_SYMBOL & _
              mArray(i, COL.License_Num) & mCOL_SYMBOL & _
              mArray(i, COL.OWNER_ORG_CODE) & mCOL_SYMBOL & _
              mArray(i, COL.OWNER_ORG_NAME) & mCOL_SYMBOL & _
              mArray(i, COL.Reg_Status) & mCOL_SYMBOL & _
              mArray(i, COL.REG_REASON_NAME) & mCOL_SYMBOL & _
              mArray(i, COL.Reg_Exp_Date) & mROW_SYMBOL
           
         arrCol = Split(strprint, CONST_COL_SYMBOL)
         If UBound(arrCol) > CONST_COL_COUNT Then
            mCOL_SYMBOL = CONST_COL_SYMBOL2
         End If
         arrRow = Split(strprint, CONST_ROW_SYMBOL)
         If UBound(arrRow) > 1 Then
            mROW_SYMBOL = CONST_COL_SYMBOL2
         End If
         .TableSep = mCOL_SYMBOL & mROW_SYMBOL
                     
         If mROW_SYMBOL <> CONST_ROW_SYMBOL Or mCOL_SYMBOL <> CONST_COL_SYMBOL Then
            strprint = mArray(i, COL.ORDER_NO) & mCOL_SYMBOL & _
                 mArray(i, COL.DOH_NO) & mCOL_SYMBOL & _
                 mArray(i, COL.License_Num) & mCOL_SYMBOL & _
                 mArray(i, COL.OWNER_ORG_CODE) & mCOL_SYMBOL & _
                 mArray(i, COL.OWNER_ORG_NAME) & mCOL_SYMBOL & _
                 mArray(i, COL.Reg_Status) & mCOL_SYMBOL & _
                 mArray(i, COL.REG_REASON_NAME) & mCOL_SYMBOL & _
                 mArray(i, COL.Reg_Exp_Date) & mROW_SYMBOL
         End If
                    
         Call .AddTable(DETAIL_FORMAT, "", strprint, pCol(), , , , , , True)
         
      Next i
      mCOL_SYMBOL = CONST_COL_SYMBOL
      mROW_SYMBOL = CONST_ROW_SYMBOL
      
      flaglastrec = True
      .TableBorder = tbNone
      .EndDoc
   
   End With
   
      Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Function GetData(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Eq_Reg_ID As String
   Dim out_Budget_Year As String
   Dim out_Upd_Equip_Status As String
   Dim out_DOC_DATE As String
   Dim out_Create_User As String
   Dim out_Create_DateTime As String
   Dim out_Update_User  As String
   Dim out_Update_DateTime As String
   Dim out_DOH_ID As String
   Dim out_REG_STATUS As String
   Dim out_OLD_REG_STATUS As String
   Dim out_REG_REASON_CODE As String
   Dim out_OLD_REG_REASON_CODE As String
   Dim out_REG_REASON_NAME As String
   Dim out_REG_EXP_DATE As String
   Dim out_OLD_REG_EXP_DATE As String
   Dim out_DOH_NO As String
   Dim out_LICENSE_NUM As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_OWNER_ORG_CODE As String
   Dim out_RENT_ORG_CODE As String
   Dim out_RENT_ORG_NAME As String
   Dim out_EQ_STATUS  As String
   Dim out_EQ_STATUS_NAME As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Eq_Reg_ID As Long
   Dim lng_Budget_Year As Long
   Dim lng_Upd_Equip_Status As Long
   Dim lng_DOC_DATE As Long
   Dim lng_Create_User As Long
   Dim lng_Create_DateTime As Long
   Dim lng_Update_User  As Long
   Dim lng_Update_DateTime As Long
   Dim lng_DOH_ID As Long
   Dim lng_REG_STATUS As Long
   Dim lng_OLD_REG_STATUS As Long
   Dim lng_REG_REASON_CODE As Long
   Dim lng_OLD_REG_REASON_CODE As Long
   Dim lng_REG_REASON_NAME As Long
   Dim lng_REG_EXP_DATE As Long
   Dim lng_OLD_REG_EXP_DATE As Long
   Dim lng_DOH_NO As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_OWNER_ORG_NAME As Long
   Dim lng_OWNER_ORG_CODE As Long
   Dim lng_RENT_ORG_CODE As Long
   Dim lng_RENT_ORG_NAME As Long
   Dim lng_EQ_STATUS  As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   GetData = False
   
   ReDim pData(0 To CONST_COL_COUNT - 1) As String

   mArray.Clear
   Call mArray.init(CONST_COL_COUNT)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_REG_ID", mParam("EQ_REG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", mParam("DOC_DATE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_REG_NO", mParam("EQ_REG_NO")) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_GetEquipRegister", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, Errcode) Then
      If Errcode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      Else
         GetData = True
         GoTo BEFORE_EXIT
      End If
   End If

   out_Eq_Reg_ID = SASDGetValue(gSaSc, rcode, "EQ_REG_ID")
   out_Budget_Year = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_Upd_Equip_Status = SASDGetValue(gSaSc, rcode, "UPD_EQUIP_STATUS")
   out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   out_Create_User = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_Create_DateTime = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_Update_User = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_Update_DateTime = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   out_DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
   out_REG_STATUS = SASDGetValue(gSaSc, rcode, "REG_STATUS")
   out_OLD_REG_STATUS = SASDGetValue(gSaSc, rcode, "OLD_REG_STATUS")
   out_REG_REASON_CODE = SASDGetValue(gSaSc, rcode, "REG_REASON_CODE")
   out_OLD_REG_REASON_CODE = SASDGetValue(gSaSc, rcode, "OLD_REG_REASON_CODE")
   out_REG_REASON_NAME = SASDGetValue(gSaSc, rcode, "REG_REASON_NAME")
   out_REG_EXP_DATE = SASDGetValue(gSaSc, rcode, "REG_EXP_DATE")
   out_OLD_REG_EXP_DATE = SASDGetValue(gSaSc, rcode, "OLD_REG_EXP_DATE")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   out_OWNER_ORG_NAME = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   out_OWNER_ORG_CODE = SASDGetValue(gSaSc, rcode, "OWNER_ORG_CODE")
   out_RENT_ORG_CODE = SASDGetValue(gSaSc, rcode, "RENT_ORG_CODE")
   out_RENT_ORG_NAME = SASDGetValue(gSaSc, rcode, "RENT_ORG_NAME")
   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_Eq_Reg_ID = 1
   lng_Budget_Year = 1
   lng_Upd_Equip_Status = 1
   lng_DOC_DATE = 1
   lng_Create_User = 1
   lng_Create_DateTime = 1
   lng_Update_User = 1
   lng_Update_DateTime = 1
   lng_DOH_ID = 1
   lng_REG_STATUS = 1
   lng_OLD_REG_STATUS = 1
   lng_REG_REASON_CODE = 1
   lng_OLD_REG_REASON_CODE = 1
   lng_REG_REASON_NAME = 1
   lng_REG_EXP_DATE = 1
   lng_OLD_REG_EXP_DATE = 1
   lng_DOH_NO = 1
   lng_LICENSE_NUM = 1
   lng_OWNER_ORG_NAME = 1
   lng_OWNER_ORG_CODE = 1
   lng_RENT_ORG_CODE = 1
   lng_RENT_ORG_NAME = 1
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1

    For i = 0 To Rowcount - 1
      pData(COL.ORDER_NO) = i + 1
      pData(COL.EQ_REG_ID) = Trim$(GetParam(out_Eq_Reg_ID, lng_Eq_Reg_ID, blnEOF))
      pData(COL.BUDGET_YEAR) = Trim$(GetParam(out_Budget_Year, lng_Budget_Year, blnEOF))
      pData(COL.Upd_Equip_Status) = Trim$(GetParam(out_Upd_Equip_Status, lng_Upd_Equip_Status, blnEOF))
      pData(COL.doc_date) = modDate.ThaiDate(Trim$(GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF)))
      pData(COL.Create_User) = Trim$(GetParam(out_Create_User, lng_Create_User, blnEOF))
      pData(COL.Create_DateTime) = modDate.ThaiDate(Trim$(GetParam(out_Create_DateTime, lng_Create_DateTime, blnEOF)))
      pData(COL.Update_User) = Trim$(GetParam(out_Update_User, lng_Update_User, blnEOF))
      pData(COL.Update_DateTime) = modDate.ThaiDate(Trim$(GetParam(out_Update_DateTime, lng_Update_DateTime, blnEOF)))
      pData(COL.DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
      pData(COL.Reg_Status) = Trim$(GetParam(out_REG_STATUS, lng_REG_STATUS, blnEOF))
      pData(COL.Reg_Exp_Date) = modDate.ThaiDate(Trim$(GetParam(out_REG_EXP_DATE, lng_REG_EXP_DATE, blnEOF)))
      pData(COL.REG_REASON_NAME) = Trim$(GetParam(out_REG_REASON_NAME, lng_REG_REASON_NAME, blnEOF))

      pData(COL.Reg_Status) = modConstants.REG_NAME
' ต่อภาษีทุกตัวอยู่แล้ว จากข้อมูลในหน้าจอ
'      If pData(COL.Reg_Status) = modConstants.REG_CODE Then
'         pData(COL.Reg_Status) = modConstants.REG_NAME
'         pData(COL.REG_REASON_NAME) = "-"
'      Else
'         pData(COL.Reg_Status) = modConstants.NON_REG_NAME
'         pData(COL.Reg_Exp_Date) = "-"
'      End If

      pData(COL.Old_Reg_Status) = Trim$(GetParam(out_OLD_REG_STATUS, lng_OLD_REG_STATUS, blnEOF))
      pData(COL.Reg_Reason_Code) = Trim$(GetParam(out_REG_REASON_CODE, lng_REG_REASON_CODE, blnEOF))
      pData(COL.Old_Reg_Reason_Code) = Trim$(GetParam(out_OLD_REG_REASON_CODE, lng_OLD_REG_REASON_CODE, blnEOF))
      pData(COL.Old_Reg_Exp_Date) = modDate.ThaiDate(Trim$(GetParam(out_OLD_REG_EXP_DATE, lng_OLD_REG_EXP_DATE, blnEOF)))
      pData(COL.DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      pData(COL.License_Num) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      pData(COL.OWNER_ORG_NAME) = Trim$(GetParam(out_OWNER_ORG_NAME, lng_OWNER_ORG_NAME, blnEOF))
      pData(COL.OWNER_ORG_CODE) = Trim$(GetParam(out_OWNER_ORG_CODE, lng_OWNER_ORG_CODE, blnEOF))
      pData(COL.RENT_ORG_CODE) = Trim$(GetParam(out_RENT_ORG_CODE, lng_RENT_ORG_CODE, blnEOF))
      pData(COL.RENT_ORG_NAME) = Trim$(GetParam(out_RENT_ORG_NAME, lng_RENT_ORG_NAME, blnEOF))
      pData(COL.EQ_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))

      mArray.Add pData
    Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strYear As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strprint As String
   Dim docDate As String
   Dim mstrBuget_type As String
   With mVSP
      
      'TextAlign = mVSP.TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If

      
      ' ======= Default Report Head  ================
      
      .TableBorder = tbNone
      
       
      .FontName = G_FONTNAMETOP
      strDate = Left$(GetServerUserDate(True), 16)
      
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", gCurrBudgetEquipDesc & "|" & TITLE_NAME & "|" & "หน้าที่ : " & mVSP.CurrentPage & ";", pCol, , , , , , True)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
         Call .TableCell(14, tcFontSize, 1, 3)
      .EndTable
      
         docDate = mArray(1, COL.doc_date)
         docDate = Mid$(docDate, 7, 4)
         strprint = "วันที่พิมพ์ : " & strDate
      .StartTable
         Call .AddTable(C_HEAD_FILE_FORMAT, "", "|" & TITLE_NAME_2 & " " & docDate & "|" & strprint & ";", pCol, , , , , False, True)
         Call .TableCell(14, tcFontSize, 1, 3)
         Call .TableCell(16, tcFontSize, 1, 1, 1, 2)
         Call .TableCell(True, tcFontBold, 1, 2)
      .EndTable

      
      Call PrintHeader
      
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If
   
   End With

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub
   
   mStartYHeader = mVSP.currentY
   
   mVSP.FontName = G_FONTNAMEHEADER
   mVSP.FontSize = G_FONTSIZEHEADER
   mVSP.FontBold = G_FONTBOLDHEADER
   tbdTemp = mVSP.TableBorder
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TableBorder = tbColumns
   
   sTableHead = "ลำดับที่|หมายเลขเครื่องจักรกล|เลขทะเบียน|รหัสศูนย์เครื่องจักรกล|ชื่อศูนย์เครื่องจักรกล|สถานะการต่ออายุภาษี|สาเหตุที่ไม่ต่ออายุภาษี|วันที่สิ้นอายุภาษี ;"
   Call mVSP.AddTable(COLUMN_FORMAT, "", sTableHead, pCol(), , , , , False)
    mVSP.TableBorder = tbBottom
    mVSP.TableBorder = tbColumns

   Call mVSP.DrawLine(mVSP.MarginLeft, mStartYHeader, mVSP.MarginLeft, mVSP.currentY)
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TableBorder = tbNone
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim strfontsize As String

   strfontsize = mVSP.FontSize
   mVSP.FontName = G_FONTNAMEBOTTOM
   mVSP.FontSize = G_FONTSIZEBOTTOM
   mVSP.FontBold = G_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.currentX = XX
   mVSP.currentY = yy
   mVSP.FontSize = strfontsize
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle

    Call ClearParam
    Exit Sub
    
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle

    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
    
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle

   Set mExcel = RHS
   Exit Property
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle

   Set mVSP = RHS
   Exit Property
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Prints = Operate(Errcode)
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Sub mVSP_EndPage()
On Error GoTo ErrHandle

   If mVSP.SaveFile Then
      If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
   End If
      
   If flaglastrec = True Then mVSP.CancelPrintFile = False
      
   Call PrintFooter
      
   If mVSP.SaveFile Then
      If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_EndPage", gErrhandler.LastErrMsg
End Sub
