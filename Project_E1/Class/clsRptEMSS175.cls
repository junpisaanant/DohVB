VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS175"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private mArrayIndex As Long
Private mColumnCountAdd As Long
Private mArrayHeadTmp As CgrdArray
Private mArrayDataTmp As CgrdArray

Private Const MODULE_NAME = "clsRptEMSS175"
Private Const SCREEN_ID = "EMSS175"
'Private Const TITLE_NAME = "บันทึกกรอบอัตรากำลังเครื่องจักรกล"
Private Const TITLE_NAME = "อัตรากำลังประจำปี"
Private Const TITLE_NAME_2 = "ครั้งที่"

Private Const C_ORIENTATION = orLandscape
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
Private Const COLUMN_FORMAT  As String = "^1.5|^3|^3|^7"
Private Const DETAIL_FORMAT  As String = "^1.5|^3|^3|<7"
'Private Const COLUMN_FORMAT  As String = "^3|^6|^6|^6|^6|^6|^6|^6|^6|^5|^5|^5;"
'Private Const DETAIL_FORMAT  As String = "^3|<6|^6|<6|<6|<6|<6|<6|^6|^5|<5|<5;"

'Private Const CONST_COL_COUNT = 12
Private Const CONST_COL_COUNT = 4


Private Enum col
   SEQ_NUMBER_COL
   EQ_FRAME_GRP_NAME
   EQ_FRAME_GRP_ID
   EQ_FRAME_GRP_DESC
   RENT_CODE_COL
   RENT_GROUP_NAME_COL
End Enum

Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private InsurType As String
Private MeterType As String
Private StartDate As String
Private EndDate As String
Private mBudgetYear As String
Private mOrderNo As String

Private mOrgCode As String
Private mOrgName As String

Dim flagLastRec As Boolean

Private mOverlayY As Double
Private strDate As String


Private Property Set clsReport_CGridArray(RHS As CgrdArray)
On Error GoTo ErrHandle
   Set mCgrdArray = RHS
   mCgrdArray.init (CONST_COL_COUNT)

   If mArrayIndex = 0 Then
      Set mArrayHeadTmp = RHS
   Else
      Set mArrayDataTmp = RHS
   End If

   Exit Property
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_CGridArray")
    Err.Raise gErrhandler.LastErrNo, "clsReport_CGridArray", gErrhandler.LastErrMsg
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)
   mArrayIndex = RHS
End Property

Private Property Let gBUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Private Property Let gORDER_NO(pValue As String)
   mOrderNo = pValue
End Property

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String
Dim pTmp1 As String
Dim pTmp2 As String
Dim pTmp3 As String
Dim pTmp4 As String
Dim pColDesc As String
Dim pformat As String
Dim i As Long

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mVSP.TableBorder
   mVSP.TableBorder = tbAll
   mVSP.FontName = G_SRH_FONTNAMEHEADER
   mVSP.FontSize = G_SRH_FONTSIZEHEADER
   mVSP.FontBold = G_SRH_FONTBOLDHEADER
   
   
   If mColumnCountAdd > 4 Then
      pTmp3 = "|^2"
   Else
      pTmp3 = "|^4"
   End If
   

   If mArrayHeadTmp.ItemCount <> 0 Then
      For i = 0 To mArrayHeadTmp.ItemCount - 1
         pTmp1 = mArrayHeadTmp(i + 1, 1)
         pTmp2 = pTmp2 & "|" & pTmp1
         mColumnCountAdd = i + 1
         pTmp4 = pTmp4 & pTmp3
      Next i
      sTableHead = "ลำดับที่|รหัสกลุ่มกรอบ|รหัสค่าเช่า|ชื่อกลุ่มเครื่องจักรกล" & pTmp2
      pformat = COLUMN_FORMAT & pTmp4 & ";"
      'Call .AddTable(pformat, "", pData, pCol)
   Else
      sTableHead = "ลำดับที่|รหัสกลุ่มกรอบ|รหัสค่าเช่า|ชื่อกลุ่มเครื่องจักรกล"
      pformat = COLUMN_FORMAT & ";"
   End If
   
   
   
'   sTableHead = "ลำดับที่|ศูนย์เครื่องจักรกล|ชื่อศูนย์เครื่องจักรกล|รูปแบบอัตรากำลัง|จำนวนหมวด;"
  Call mVSP.AddTable(pformat, "", sTableHead, pCol())

   mVSP.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim strprint As String
Dim Row_Num As String
Dim pCol() As Long
Dim startY As Long
Dim sStatus As String
Dim pTmp1 As String
Dim pTmp2 As String
Dim pTmp3 As String
Dim pTmp4 As String
Dim pDetailFormat As String

   Operate = False

   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      flagLastRec = False
      .StartDoc

      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL


       startY = mVSP.currentY
       lngTextHeight = mVSP.currentY - startY   ' เก็บความสูงของ text
      .TableBorder = tbAll

      If mColumnCountAdd > 4 Then
         pTmp1 = "|>2"
      Else
         pTmp1 = "|>4"
      End If
      
      For i = 1 To mColumnCountAdd
         pTmp2 = pTmp2 & pTmp1
      Next i
      
      pDetailFormat = DETAIL_FORMAT & pTmp2 & ";"

      pTmp4 = ""




      

      For i = 1 To mArrayDataTmp.ItemCount
         Row_Num = i

         For j = RENT_GROUP_NAME_COL + 1 To (mColumnCountAdd + RENT_GROUP_NAME_COL + 1) - 1
            pTmp3 = mArrayDataTmp(i, j)
            pTmp4 = pTmp4 & "|" & IIf(mArrayDataTmp(i, col.RENT_GROUP_NAME_COL) = "", pTmp3, " ")
         Next j

         strprint = mArrayDataTmp(i, col.SEQ_NUMBER_COL) & "|" & _
         mArrayDataTmp(i, col.EQ_FRAME_GRP_NAME) & "|" & _
         mArrayDataTmp(i, col.RENT_CODE_COL) & "|" & _
         mArrayDataTmp(i, col.RENT_GROUP_NAME_COL) & pTmp4

         .StartTable
            Call mVSP.AddTable(pDetailFormat, "", strprint, pCol())
            If InStr(1, mArrayDataTmp(i, col.EQ_FRAME_GRP_NAME), "ผลรวม") <> 0 Then
               Call .TableCell(True, tcFontBold, 1, 2)
            End If
         .EndTable
         pTmp3 = ""
         pTmp4 = ""
      Next i
            
      flagLastRec = True

      .EndDoc
      .TableBorder = tbNone

   End With

   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim mfontsize As Long

   mfontsize = mVSP.FontSize
   mVSP.FontName = G_SRH_FONTNAMEBOTTOM
   mVSP.FontSize = G_SRH_FONTSIZEBOTTOM
   mVSP.FontBold = G_SRH_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
'   mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.FontSize = mfontsize
   mVSP.currentX = XX
   mVSP.currentY = yy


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

    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mCgrdArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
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

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errCode As Long) As Boolean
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

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle

   'Set mcgrdArray = New CgrdArray
   If Not Operate(errCode) Then
      Previews = False
   Else
      Previews = True
   End If


   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(errCode)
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

      If flagLastRec = True Then mVSP.CancelPrintFile = False

      Call PrintFooter

      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strSortItem As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim pCol() As Long
   Dim strprint As String
   
   Dim strHeader As String
   Dim strCondition As String
   
   With mVSP

'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub
      
      If Trim$(strDate) = Empty Then
         strDate = ModMain.GetServerUserDate(True)
      End If
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If


      mBudgetYear = mParam("BUDGET_YEAR")
      mOrderNo = mParam("ORDER_NO")
      mOrgCode = mParam("ORG_CODE")
      mOrgName = mParam("ORG_NAME")

      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      strHeader = TITLE_NAME & " " & mBudgetYear & " " & TITLE_NAME_2 & " " & mOrderNo
      
      If mOrgCode <> gConstOrgAddressFormat Then
         strCondition = "เงื่อนไข : " & "ศูนย์เครื่องจักรกล" & " " & mOrgCode & " " & mOrgName
      Else
         strCondition = ""
      End If
      strprint = ""
       
      strprint = "งบประมาณ " & mParam("BUDGET_YEAR") & " " & TITLE_NAME_2 & " " & mParam("ORDER_NO")
      If mParam("ORDER_NO") = mParam("CURRENT_ORDER_NO") Then strprint = strprint & "(กรอบอัตรากำลังล่าสุด)"
      
      
      Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME & strprint, "", strDate, , True, , , , strCondition)
      
      .TableBorder = tbNone
      
      .TextAlign = taRightTop
      .FontName = G_SRH_FONTNAMEPAGEDATE
      .FontSize = G_SRH_FONTSIZEPAGEDATE
      .FontBold = False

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


