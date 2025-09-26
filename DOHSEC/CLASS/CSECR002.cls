VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSECR002"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "CSECR002"

'Generic Var
Private WithEvents m_vsp As VSPrinter7LibCtl.VSPrinter
Attribute m_vsp.VB_VarHelpID = -1
Private m_sErrMsg As String
Private m_sExportFile  As String
Private m_Param As Dictionary
Private m_lPageWidth As String

'InutParam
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
   m_Param.RemoveAll
End Sub

Public Sub Param_Add(ByVal Name As String, ByVal Value As String)
On Error GoTo 0
   m_Param.Add Name, Value
End Sub

Public Property Set VSPrinter(vp As VSPrinter7LibCtl.VSPrinter)
On Error GoTo 0
   Set m_vsp = vp
End Property


Public Property Get ErrMsg() As String
On Error GoTo 0
   ErrMsg = m_sErrMsg
End Property


Private Sub Class_Initialize()
   Set m_Param = Create_Dictionary
End Sub

Private Sub Class_Terminate()
   Set m_vsp = Nothing
   m_Param.RemoveAll
   Set m_Param = Nothing
End Sub


Public Function CreateReport() As Boolean
On Error GoTo ERR_HANDLE
   Dim i As Long, no As Long
   Dim n As Long
   Dim s As String, OLD_GROUP As String, OLD_ORG As String
   Dim sFormat As String, sData As String, fData As String
      
   CreateReport = False
   
   'GetPrint DateTime
   If Not SASC_AddValue("USER_ID", m_Param("USER_ID"), m_sErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", m_Param("USER_NAME"), m_sErrMsg) Then Exit Function
   If Not SASC_CallService("SEC_GetDateTime", m_sErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(m_sErrMsg) Then Exit Function
   m_sPrintDate = DateFormat(g_SASC.GetValue("DATE_TIME"), dfVarStrYYYYMMDD_ENG, dfVarStrShort_THA, True)
   'GenReport
   If Not SASC_AddValue("USER_ID", m_Param("USER_ID"), m_sErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", m_Param("USER_NAME"), m_sErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_Param("APP_ID"), m_sErrMsg) Then Exit Function
   If m_Param.Exists("GROUP_ID") Then
      If Not SASC_AddValue("GROUP_ID", m_Param("GROUP_ID"), m_sErrMsg) Then Exit Function
   End If
                     
   If m_Param.Exists("ORG_CODE1") And m_Param.Exists("ORG_CODE2") Then
      If Not SASC_AddValue("ORG_CODE", m_Param("ORG_CODE1"), m_sErrMsg, 0) Then Exit Function
      If Not SASC_AddValue("ORG_CODE", m_Param("ORG_CODE2"), m_sErrMsg, 1) Then Exit Function
   End If
   
   If m_Param.Exists("ORG_SUBCODE1") And m_Param.Exists("ORG_SUBCODE2") Then
      If Not SASC_AddValue("ORG_SUBCODE", m_Param("ORG_SUBCODE1"), m_sErrMsg, 0) Then Exit Function
      If Not SASC_AddValue("ORG_SUBCODE", m_Param("ORG_SUBCODE2"), m_sErrMsg, 1) Then Exit Function
   End If
   
   If m_Param.Exists("STATUS") Then
      If Not SASC_AddValue("STATUS", m_Param("STATUS"), m_sErrMsg) Then Exit Function
   End If
   
   'Query Report
   If Not SASC_CallService("SEC_Rep002", m_sErrMsg, g_lTOReport) Then Exit Function
   If Not SASC_RetOK(m_sErrMsg) Then Exit Function
   
   'Process Content
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   
   'Init VSPrinter
   VSP_Init_Default m_vsp, orPortrait
   m_lPageWidth = m_vsp.PageWidth - (m_vsp.MarginLeft + m_vsp.MarginRight)
      
   'Render Report
   mFirstPage = True
   sFormat = "^2|<8|<3|<6|^2;"
   sFormat = VSP_CalTable(sFormat, m_lPageWidth, m_lColPos())
   If Len(m_sExportFile) > 0 Then
      Set fs = Create_FileSystem
      Set ts = fs.OpenTextFile(m_sExportFile, ForWriting, True)
   End If
   m_vsp.StartDoc
   For i = 0 To n - 1
      s = g_SASC.GetPackedValue("GROUP_NAME", i)
      If OLD_GROUP <> s Then
         m_vsp.Paragraph = "กลุ่มผู้ใช้: " & s
         OLD_GROUP = s
         OLD_ORG = ""
         no = 0
      End If
      s = g_SASC.GetPackedValue("ORG_NAME", i)
         OLD_ORG = s
         sData = Format(no + 1, "#,##0") & "|" & OLD_ORG & "|" & g_SASC.GetPackedValue("USER_NAME", i)
         sData = sData & "|" & g_SASC.GetPackedValue("FIRSTNAME", i) & " " & g_SASC.GetPackedValue("LASTNAME", i) & "|" & g_SASC.GetPackedValue("STATUS", i)
         
         
         
                  
         fData = mFormatFileType2 & Format(no + 1, "#,##0") & mFormatFileType2 & mFormatFileType1 & _
                 mFormatFileType2 & OLD_ORG & mFormatFileType2 & mFormatFileType1 & _
                 mFormatFileType2 & g_SASC.GetPackedValue("USER_NAME", i) & mFormatFileType2 & mFormatFileType1 & _
                 mFormatFileType2 & g_SASC.GetPackedValue("FIRSTNAME", i) & mFormatFileType2 & mFormatFileType1 & _
                 mFormatFileType2 & g_SASC.GetPackedValue("LASTNAME", i) & mFormatFileType2 & mFormatFileType1 & _
                 mFormatFileType2 & g_SASC.GetPackedValue("STATUS", i) & mFormatFileType2 & mFormatFileType1
      
      
      If Len(g_SASC.GetPackedValue("USER_ID", i)) > 0 Then
         If Len(m_sExportFile) > 0 Then
            ts.WriteLine fData
         End If
         m_vsp.AddTable sFormat, "", sData
         no = no + 1
      End If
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
      m_vsp.font.Bold = True
      m_vsp.TextAlign = taCenterMiddle
      m_vsp.Paragraph = "รายงานรายชื่อผู้ใช้ในกลุ่ม"
      m_vsp.font.Bold = False
      
      m_vsp.TextAlign = taRightMiddle
      
      m_vsp.Paragraph = m_sPrintDate
      
      m_vsp.TextAlign = taLeftMiddle
      sData = "ระบบงาน=" & m_Param("APP_NAME")
      If m_Param.Exists("GROUP_ID") Then
         sData = sData & ", กลุ่มผู้ใช้=" & m_Param("GROUP_NAME")
      End If
      If m_Param.Exists("ORG_CODE1") Then
         sData = sData & ", หน่วยงาน=จาก" & m_Param("ORG_CODE1") & "-" & m_Param("ORG_SUBCODE1")
         sData = sData & " ถึง " & m_Param("ORG_CODE2") & "-" & m_Param("ORG_SUBCODE2")
      End If
      If m_Param.Exists("STATUS") Then
         sData = sData & ", สถานะ=" & m_Param("STATUS_NAME")
      End If
      m_vsp.Paragraph = "เงื่อนไข: " & sData
      
      If Len(m_sExportFile) > 0 Then
         ts.WriteLine "เงื่อนไข: " & sData
      End If
      
   End If
   
   sFormat = "^2|^8|^3|^6|^2;"
   sFormat = VSP_CalTable(sFormat, m_lPageWidth, col())
   
   sData = "ลำดับที่|หน่วยงาน|ชื่อผู้ใช้|ชื่อ - สกุล|สถานะ;"
   fData = "ลำดับที่" & mFormatFileType1 & "หน่วยงาน" & mFormatFileType1 & "ชื่อผู้ใช้" & mFormatFileType1 & "ชื่อ - สกุล" & mFormatFileType1 & "สถานะ;"
   
   If Len(m_sExportFile) > 0 And mFirstPage Then
      ts.WriteLine fData
      mFirstPage = False
   End If
   
   m_vsp.TableBorder = tbAll
   m_vsp.AddTable sFormat, "", sData, , RGB(250, 250, 200)
   m_vsp.TableBorder = tbNone
   
   
   
End Sub



