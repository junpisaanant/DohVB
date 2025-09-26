VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CORGR001"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "CORGR001"

'Generic Var
Private WithEvents m_vsp As VSPrinter7LibCtl.VSPrinter
Attribute m_vsp.VB_VarHelpID = -1
Private m_sErrMsg As String
Private m_sExportFile  As String
Private m_sParamName() As String
Private m_sParamValue() As String
Private m_lParamCount As Long
Private m_lPageWidth As String

'InutParam
Private m_sUSER_ID As String
Private m_sUSER_NAME As String
Private m_sORG_CODE(0 To 1) As String
Private m_sORG_SUBCODE(0 To 1) As String
Private m_sSTATUS As String

Private m_lColPos() As Long
Private m_sPrintDate As String



Private mFIleType As String
Private mFormatFileType1 As String
Private mFormatFileType2 As String
Private fs As FileSystemObject
Private ts As TextStream
Private mFirstPage As Boolean
Public Property Let ExportFileName(ByVal s As String)
   If InStr(1, s, ".") = 0 Then
      m_sExportFile = s & ".csv"
   Else
      m_sExportFile = s
   End If

   mFIleType = Mid$(s, InStrRev(s, ".") + 1, Len(s))
   
   If mFIleType = "csv" Or mFIleType = "CSV" Then
      mFormatFileType1 = ","
      mFormatFileType2 = """"
   ElseIf mFIleType = "txt" Or mFIleType = "TXT" Then
      mFormatFileType1 = "|"
      mFormatFileType2 = ""
   Else
      mFormatFileType1 = "|"
      mFormatFileType2 = ""
   End If

End Property


Public Sub Param_Clear()
On Error GoTo 0
   Erase m_sParamName
   Erase m_sParamValue
   m_lParamCount = 0
End Sub

Public Sub Param_Add(ByVal Name As String, ByVal Value As String)
On Error GoTo 0
   ReDim Preserve m_sParamName(0 To m_lParamCount)
   ReDim Preserve m_sParamValue(0 To m_lParamCount)
   m_sParamName(m_lParamCount) = Name
   m_sParamValue(m_lParamCount) = Value
   m_lParamCount = m_lParamCount + 1
End Sub


Private Sub Param_Assign()
On Error GoTo 0
   Dim i As Long

   For i = 0 To m_lParamCount - 1
      Select Case m_sParamName(i)
         Case "USER_ID"
            m_sUSER_ID = m_sParamValue(i)
            
         Case "USER_NAME"
            m_sUSER_NAME = m_sParamValue(i)
            
         Case "ORG_CODE1"
            m_sORG_CODE(0) = m_sParamValue(i)
            
         Case "ORG_CODE2"
            m_sORG_CODE(1) = m_sParamValue(i)
            
         Case "ORG_SUBCODE1"
            m_sORG_SUBCODE(0) = m_sParamValue(i)
            
         Case "ORG_SUBCODE2"
            m_sORG_SUBCODE(1) = m_sParamValue(i)
            
         Case "STATUS"
            m_sSTATUS = m_sParamValue(i)
      End Select
   Next i
   
End Sub

Public Property Set VSPrinter(vp As VSPrinter7LibCtl.VSPrinter)
On Error GoTo 0
   Set m_vsp = vp
End Property


Public Property Get ErrMsg() As String
On Error GoTo 0
   ErrMsg = m_sErrMsg
End Property


Private Sub Class_Terminate()
   Set m_vsp = Nothing
   Erase m_sParamName
   Erase m_sParamValue
End Sub


Public Function CreateReport() As Boolean
On Error GoTo ERR_HANDLE
   Dim i As Long
   Dim n As Long
   Dim s As String, ORG_CENTER As String
   Dim sFormat As String, sData As String, fData As String


   CreateReport = False
   
   Param_Assign
   'GetPrint DateTime
   If Not SASC_AddValue("USER_ID", m_sUSER_ID, m_sErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", m_sUSER_NAME, m_sErrMsg) Then Exit Function
   If Not SASC_CallService("SEC_GetDateTime", m_sErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(m_sErrMsg) Then Exit Function
   m_sPrintDate = DateFormat(g_SASC.GetValue("DATE_TIME"), dfVarStrYYYYMMDD_ENG, dfVarStrShort_THA, True)
   
   'GenReport
   If Not SASC_AddValue("USER_ID", m_sUSER_ID, m_sErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", m_sUSER_NAME, m_sErrMsg) Then Exit Function
   If Len(m_sORG_CODE(0)) > 0 Then
      If Not SASC_AddValue("ORG_CODE", m_sORG_CODE(0), m_sErrMsg, 0) Then Exit Function
      If Not SASC_AddValue("ORG_CODE", m_sORG_CODE(1), m_sErrMsg, 1) Then Exit Function
   End If
   If Len(m_sORG_SUBCODE(0)) > 0 Then
      If Not SASC_AddValue("ORG_SUBCODE", m_sORG_SUBCODE(0), m_sErrMsg, 0) Then Exit Function
      If Not SASC_AddValue("ORG_SUBCODE", m_sORG_SUBCODE(1), m_sErrMsg, 1) Then Exit Function
   End If
   If Len(m_sSTATUS) > 0 Then
      If Not SASC_AddValue("STATUS", m_sSTATUS, m_sErrMsg) Then Exit Function
   End If
               
   'Query Report
   If Not SASC_CallService("ORG_Rep001", m_sErrMsg, g_lTOReport) Then Exit Function
   If Not SASC_RetOK(m_sErrMsg) Then Exit Function
   
   'Process Content
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   
   'Init VSPrinter
   VSP_Init_Default m_vsp, orLandscape
   m_lPageWidth = m_vsp.PageWidth - (m_vsp.MarginLeft + m_vsp.MarginRight)
      
   'Render Report
   mFirstPage = True
   sFormat = "~^1|~^2|<3|^2|<2|<2|^1|<3;"
   sFormat = VSP_CalTable(sFormat, m_lPageWidth, m_lColPos())
   If Len(m_sExportFile) > 0 Then
      Set fs = Create_FileSystem
      Set ts = fs.OpenTextFile(m_sExportFile, ForWriting, True)
   End If
   m_vsp.StartDoc
   For i = 0 To n - 1
      s = g_SASC.GetPackedValue("ORG_CENTER", i)
      If ORG_CENTER <> s Then
         ORG_CENTER = s
         m_vsp.Paragraph = IIf(ORG_CENTER = "Y", "หน่วยงานส่วนกลาง", "หน่วยงานส่วนภูมิภาค")
      End If
      sData = Format(i + 1, "#,##0") & "|" & g_SASC.GetPackedValue("ORG_CODE", i) & "-" & g_SASC.GetPackedValue("ORG_SUBCODE", i)
      sData = sData & "|" & g_SASC.GetPackedValue("ORG_NAME", i) & "|" & g_SASC.GetPackedValue("ORG_TASK", i)
      sData = sData & "|" & g_SASC.GetPackedValue("PRV_NAME", i) & "|" & g_SASC.GetPackedValue("REGION_NAME", i)
      sData = sData & "|" & g_SASC.GetPackedValue("STATUS", i) & "|" & g_SASC.GetPackedValue("ORG_NAME_PARENT", i)
      
      
      fData = mFormatFileType2 & Format(i + 1, "#,##0") & mFormatFileType2 & mFormatFileType1 & _
        mFormatFileType2 & g_SASC.GetPackedValue("ORG_CODE", i) & "-" & g_SASC.GetPackedValue("ORG_SUBCODE", i) & mFormatFileType2 & mFormatFileType1 & _
        mFormatFileType2 & g_SASC.GetPackedValue("ORG_TASK", i) & mFormatFileType2 & mFormatFileType1 & _
        mFormatFileType2 & g_SASC.GetPackedValue("PRV_NAME", i) & mFormatFileType2 & mFormatFileType1 & _
        mFormatFileType2 & g_SASC.GetPackedValue("REGION_NAME", i) & mFormatFileType2 & mFormatFileType1 & _
        mFormatFileType2 & g_SASC.GetPackedValue("STATUS", i) & mFormatFileType2 & mFormatFileType1 & _
        mFormatFileType2 & g_SASC.GetPackedValue("ORG_NAME_PARENT", i) & mFormatFileType2 & mFormatFileType1

      
      If Len(m_sExportFile) > 0 Then
         ts.WriteLine fData
      End If
      m_vsp.AddTable sFormat, "", sData
   Next i
   If Len(m_sExportFile) > 0 Then
      ts.Close
      Set ts = Nothing
      Set fs = Nothing
   End If
   
   
   'Report Conplete
   m_vsp.EndDoc
   
   CreateReport = True
   Exit Function
ERR_HANDLE:
   m_sErrMsg = Error$
   m_vsp.EndDoc
   If Len(m_sExportFile) > 0 Then
      Set fs = Nothing
      If Not ts Is Nothing Then
         ts.Close
         Set ts = Nothing
      End If
   End If
End Function


Private Sub m_vsp_EndDoc()
   m_vsp.DrawLine m_vsp.MarginLeft, m_vsp.currentY, m_lPageWidth + m_vsp.MarginLeft, m_vsp.currentY
End Sub

Private Sub m_vsp_EndPage()
   m_vsp.DrawLine m_vsp.MarginLeft, m_vsp.currentY, m_lPageWidth + m_vsp.MarginLeft, m_vsp.currentY
End Sub

Private Sub m_vsp_NewPage()
On Error GoTo 0
   Dim col() As Long
   Dim sFormat As String, sData As String, fData As String
   
   If m_vsp.CurrentPage = 1 Then
      m_vsp.Font.Bold = True
      m_vsp.TextAlign = taCenterMiddle
      m_vsp.Paragraph = "รายงานรายชื่อหน่วยงานในกรมทางหลวง"
      m_vsp.Font.Bold = False
      
      m_vsp.TextAlign = taRightMiddle
      
      m_vsp.Paragraph = m_sPrintDate
      
      m_vsp.TextAlign = taLeftMiddle
      If Len(m_sORG_CODE(0)) > 0 Then
         sData = "รหัสหน่วยงาน จาก=" & m_sORG_CODE(0) & IIf(Len(m_sORG_SUBCODE(0)) = 0, "", "-" & m_sORG_SUBCODE(0))
         sData = sData & " ถึง " & m_sORG_CODE(1) & IIf(Len(m_sORG_SUBCODE(1)) = 0, "", "-" & m_sORG_SUBCODE(1))
      End If
      If Len(m_sSTATUS) > 0 Then
         sData = sData & IIf(Len(sData) > 0, ",", "") & "สถานะ=" & IIf(m_sSTATUS = CODE_STATUS_E, DESC_STATUS_E, DESC_STATUS_D)
      End If
      m_vsp.Paragraph = "เงื่อนไข: " & sData
      
      If Len(m_sExportFile) > 0 Then
         ts.WriteLine "เงื่อนไข: " & sData
      End If
      
   End If
   
   sFormat = "~^1|~^2|~^3|~^2|~^2|~^2|~^1|~^3;"
   sFormat = VSP_CalTable(sFormat, m_lPageWidth, col())
   sData = "ลำดับที่|รหัสหน่วยงาน|ชื่อหน่วยงาน|ประเภทงาน|จังหวัด|ภาค|สถานะ|สังกัดหน่วยงาน;"
  
   fData = "ลำดับที่" & mFormatFileType1 & "รหัสหน่วยงาน" & mFormatFileType1 & "ชื่อหน่วยงาน" & mFormatFileType1 & "ประเภทงาน" & mFormatFileType1 & "จังหวัด" & mFormatFileType1 & "ภาค" & mFormatFileType1 & "สถานะ" & mFormatFileType1 & "สังกัดหน่วยงาน;"
   
   If Len(m_sExportFile) > 0 And mFirstPage Then
      ts.WriteLine fData
      mFirstPage = False
   End If
   
   
   m_vsp.TableBorder = tbAll
   m_vsp.AddTable sFormat, "", sData, , RGB(250, 250, 200)
   m_vsp.TableBorder = tbNone
   
   
   
End Sub

