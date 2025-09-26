VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ucrLookupOrg 
   AutoRedraw      =   -1  'True
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6195
   ClipControls    =   0   'False
   ScaleHeight     =   375
   ScaleWidth      =   6195
   Begin VB.CommandButton cmdOrg 
      Appearance      =   0  'Flat
      Caption         =   "..."
      Height          =   345
      Left            =   2070
      MaskColor       =   &H80000012&
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      WhatsThisHelpID =   2
      Width           =   360
   End
   Begin MSMask.MaskEdBox mskOrgCode 
      Height          =   300
      Left            =   1350
      TabIndex        =   0
      Top             =   30
      Width           =   720
      _ExtentX        =   1270
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   6
      Mask            =   "AAA-AA"
      PromptChar      =   "_"
   End
   Begin SmartUI.SUITextCtrl txtOrgDesc 
      Height          =   345
      Left            =   2430
      TabIndex        =   2
      Top             =   15
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   609
      enabled         =   "True"
      maxlength       =   "0"
      inputstyle      =   "1"
      passwordchar    =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captionwidth    =   "0"
      caption         =   ""
      captioncolor    =   -2147483640
      backcolor       =   16777215
      BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      text            =   ""
      textcolor       =   0
      textbackcolor   =   -2147483643
      textdisablefgcolor=   0
      textdisablebkcolor=   -2147483633
      textlockedcolor =   16709867
      textalignment   =   0
      bordercolor     =   -2147483642
      hinttext        =   ""
      tabonenter      =   -1  'True
      locked          =   -1  'True
      appearance      =   0
   End
   Begin VB.Label lblCaption 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "หน่วยงาน :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   225
      Left            =   0
      TabIndex        =   3
      Top             =   75
      Width           =   1335
   End
End
Attribute VB_Name = "ucrLookupOrg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_MASK_ORG As String = "___-__"

Private m_clr_bk As Ole_Color
Private m_clr_txt As Ole_Color
Private m_clr_cap As Ole_Color
Private m_isEnabled As Boolean

Private m_sOrgID  As String
Private m_sOrgCode As String
Private m_sOrgSubCode As String
Private m_sOrgLevel As String
Private m_sOrgIntType As String
Private m_sOrgName As String

Public Event CodeChange()

Public Sub Clear()
   m_sOrgID = ""
   m_sOrgCode = ""
   m_sOrgSubCode = ""
   m_sOrgName = ""
   mskOrgCode.Text = CONST_MASK_ORG
   txtOrgDesc.Text = ""
End Sub


Public Property Get Text() As String
   Text = mskOrgCode.Text
End Property



Private Sub cmdOrg_Click()
On Error GoTo ERR_HANDLER
   Dim frm As frmOrgList
   Dim s As String
   If Not UserControl.Ambient.UserMode Then Exit Sub
   Set frm = New frmOrgList
   frm.OrgLevel = m_sOrgLevel
   frm.OrgIntType = m_sOrgIntType
   frm.Show vbModal, UserControl.Parent
   If frm.RetVal = ev_RET_OK Then
      m_sOrgID = frm.RetID
      m_sOrgCode = frm.RetCode
      m_sOrgSubCode = frm.RetSubCode
      mskOrgCode.Text = Format(m_sOrgCode, "000") & "-" & Format(m_sOrgSubCode, "00")
      m_sOrgName = frm.RetName
      txtOrgDesc.Text = frm.RetName
      Unload frm
      RaiseEvent CodeChange
   Else
      Unload frm
   End If
   
   
   Exit Sub
ERR_HANDLER:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
   If Not UserControl.Ambient.UserMode Then Exit Sub
   mskOrgCode.SelStart = 0
   mskOrgCode.SelLength = Len(mskOrgCode.Text)
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ERR_HANDLER
   Dim s As String
   
   If Not UserControl.Ambient.UserMode Then Exit Sub
   UserControl.Parent.Enabled = False
   Screen.MousePointer = vbHourglass
   
   If KeyAscii = vbKeyReturn Then
      KeyAscii = 0
      If Not GetOrg(s) Then
         Call ShowMsg(s, vbInformation, g_SASC.fmtDBErrMsg)
      Else
         SendKeys "{TAB}"
      End If
   ElseIf KeyAscii >= 97 And KeyAscii <= 122 Then
      KeyAscii = KeyAscii - 32
   End If
   
   Screen.MousePointer = vbDefault
   UserControl.Parent.Enabled = True
   
   Exit Sub
ERR_HANDLER:
   Screen.MousePointer = vbDefault
   UserControl.Parent.Enabled = True
End Sub

Private Sub mskOrgCode_Validate(Cancel As Boolean)
   On Error Resume Next
   Dim B As Boolean
   Dim s() As String
   If Not UserControl.Ambient.UserMode Then Exit Sub
   s = Split(Replace(mskOrgCode.Text, "_", ""), "-")
   s(0) = IIf(Len(Trim$(s(0))) = 0, "", Format$(s(0), "000"))
   If Len(s(0)) > 0 Then
      s(1) = IIf(Len(Trim$(s(1))) = 0, "00", Format$(s(1), "00"))
      If (s(0) <> m_sOrgCode Or s(1) <> m_sOrgSubCode) And Len(m_sOrgID) > 0 Then
         mskOrgCode.Text = m_sOrgCode & "-" & m_sOrgSubCode
      Else
         mskOrgCode.Text = s(0) & "-" & s(1)
      End If
   ElseIf Len(s(0)) = 0 And Len(s(1)) = 0 Then
      If Len(m_sOrgID) > 0 Then
         B = True
      End If
      m_sOrgID = ""
      m_sOrgCode = ""
      m_sOrgSubCode = ""
      m_sOrgName = ""
      txtOrgDesc.Text = ""
      If B Then
         RaiseEvent CodeChange
      End If
   End If
End Sub


Private Sub UserControl_ExitFocus()
   On Error Resume Next
   Dim B As Boolean
   Dim s() As String
   If Not UserControl.Ambient.UserMode Then Exit Sub
   s = Split(Replace(mskOrgCode.Text, "_", ""), "-")
   s(0) = IIf(Len(Trim$(s(0))) = 0, "", Format$(s(0), "000"))
   If Len(s(0)) > 0 Then
      s(1) = IIf(Len(Trim$(s(1))) = 0, "00", Format$(s(1), "00"))
      If (s(0) <> m_sOrgCode Or s(1) <> m_sOrgSubCode) And Len(m_sOrgID) > 0 Then
         mskOrgCode.Text = m_sOrgCode & "-" & m_sOrgSubCode
      Else
         mskOrgCode.Text = s(0) & "-" & s(1)
      End If
   ElseIf Len(s(0)) = 0 And Len(s(1)) = 0 Then
      If Len(m_sOrgID) > 0 Then
         B = True
      End If
      m_sOrgID = ""
      m_sOrgCode = ""
      m_sOrgSubCode = ""
      m_sOrgName = ""
      txtOrgDesc.Text = ""
      If B Then
         RaiseEvent CodeChange
      End If
   End If
End Sub

Private Sub UserControl_InitProperties()
   m_clr_bk = vbButtonFace
   m_clr_txt = vbWindowText
   m_clr_cap = vbWindowText
   m_isEnabled = True
   
   Me.BackColor = m_clr_bk
   Me.TextColor = m_clr_txt
   lblCaption.ForeColor = m_clr_cap
   UserControl.Height = 375
   UserControl.Width = 6180
   
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
   m_clr_bk = PropBag.ReadProperty("clr_bk", vbButtonFace)
   UserControl.BackColor = m_clr_bk
   txtOrgDesc.BackColor = m_clr_bk
   
   m_clr_txt = PropBag.ReadProperty("clr_txt", vbWindowText)
   mskOrgCode.ForeColor = m_clr_txt
   txtOrgDesc.TextColor = m_clr_txt
   
   m_clr_cap = PropBag.ReadProperty("clr_cap", vbWindowText)
   lblCaption.ForeColor = m_clr_cap
   
   lblCaption.Caption = PropBag.ReadProperty("caption", "หน่วยงาน :")
   
   m_isEnabled = PropBag.ReadProperty("enabled", True)
   mskOrgCode.Enabled = m_isEnabled
   cmdOrg.Enabled = m_isEnabled
End Sub


Private Sub UserControl_Resize()
   If UserControl.Width > 2670 Then
      txtOrgDesc.Width = UserControl.Width - txtOrgDesc.Left
   End If
   UserControl.Height = 375
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   PropBag.WriteProperty "clr_bk", m_clr_bk, vbButtonFace
   PropBag.WriteProperty "clr_txt", m_clr_txt, vbWindowText
   PropBag.WriteProperty "clr_cap", m_clr_cap, vbWindowText
   PropBag.WriteProperty "caption", lblCaption.Caption, ""
   PropBag.WriteProperty "enabled", m_isEnabled, True
End Sub

Public Property Get BackColor() As Ole_Color
   BackColor = m_clr_bk
End Property

Public Property Let BackColor(ByVal c As Ole_Color)
   m_clr_bk = c
   UserControl.BackColor = m_clr_bk
   txtOrgDesc.BackColor = m_clr_bk
   PropertyChanged "clr_bk"
End Property

Public Property Get TextColor() As Ole_Color
   TextColor = m_clr_txt
End Property

Public Property Let TextColor(ByVal c As Ole_Color)
   m_clr_txt = c
   mskOrgCode.ForeColor = m_clr_txt
   txtOrgDesc.TextColor = m_clr_txt
   PropertyChanged "clr_txt"
End Property

Public Property Get CaptionColor() As Ole_Color
   CaptionColor = m_clr_cap
End Property

Public Property Let CaptionColor(ByVal c As Ole_Color)
   m_clr_cap = c
   lblCaption.ForeColor = m_clr_cap
   PropertyChanged "clr_txt"
End Property

Public Property Get Enabled() As Boolean
   Enabled = m_isEnabled
End Property

Public Property Let Enabled(ByVal B As Boolean)
   m_isEnabled = B
   mskOrgCode.Enabled = m_isEnabled
   cmdOrg.Enabled = m_isEnabled
   PropertyChanged "enabled"
End Property

Public Property Get Caption() As String
   Caption = lblCaption.Caption
End Property

Public Property Let Caption(ByVal s As String)
   lblCaption.Caption = s
   PropertyChanged "caption"
End Property

Public Property Get ORG_ID() As String
   ORG_ID = m_sOrgID
End Property

Public Property Get ORG_CODE() As String
   ORG_CODE = m_sOrgCode
End Property

Public Property Get ORG_SUBCODE() As String
   ORG_SUBCODE = m_sOrgSubCode
End Property

Public Property Get ORG_NAME() As String
   ORG_NAME = m_sOrgName
End Property


Public Property Get ORG_LEVEL() As String
   ORG_LEVEL = m_sOrgLevel
End Property

Public Property Let ORG_LEVEL(ByVal s As String)
    m_sOrgLevel = s
End Property

Public Property Get ORG_INT_TYPE() As String
   ORG_INT_TYPE = m_sOrgIntType
End Property

Public Property Let ORG_INT_TYPE(ByVal s As String)
    m_sOrgIntType = s
End Property


Public Property Get IsEmpty() As Boolean
   IsEmpty = (mskOrgCode.Text = CONST_MASK_ORG)
End Property

Public Property Get isValidCode() As Boolean
   Dim s() As String
      
   s = Split(Replace(mskOrgCode.Text, "_", ""), "-")
   s(0) = IIf(Len(Trim$(s(0))) = 0, "", Format$(s(0), "000"))
   If Len(s(0)) > 0 Then
      s(1) = IIf(Len(Trim$(s(1))) = 0, "00", Format$(s(1), "00"))
   End If
   If s(0) <> m_sOrgCode Or s(1) <> m_sOrgSubCode Then
      If Len(s(0)) = 0 And Len(s(1)) = 0 Then
         isValidCode = True 'Code is Empty
      Else
         isValidCode = False
      End If
   Else
      isValidCode = True
   End If
End Property

   
   
Public Function GetOrg(ByRef ErrMsg As String, Optional ByVal OrgID As String = "") As Boolean
   Dim s() As String
   Dim n As Long
   Dim B As Boolean
   
   GetOrg = False
   
   
   If Len(OrgID) = 0 Then
      s = Split(Replace(mskOrgCode.Text, "_", ""), "-")
      s(0) = IIf(Len(Trim$(s(0))) = 0, "", Format$(s(0), "000"))
      If Len(s(0)) = 0 Then
         If Len(m_sOrgID) > 0 Then
            B = True
         End If
         m_sOrgID = ""
         m_sOrgCode = ""
         m_sOrgSubCode = ""
         m_sOrgName = ""
         mskOrgCode.Text = CONST_MASK_ORG
         txtOrgDesc.Text = ""
         If B Then
            RaiseEvent CodeChange
         End If
         GetOrg = True
         Exit Function
      End If
      s(1) = IIf(Len(Trim$(s(1))) = 0, "00", Format$(s(1), "00"))
      mskOrgCode.Text = s(0) & "-" & s(1)
   End If
      
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Len(OrgID) = 0 Then
      If Not SASC_AddValue("ORG_CODE", s(0), ErrMsg) Then Exit Function
      If Not SASC_AddValue("ORG_SUBCODE", s(1), ErrMsg) Then Exit Function
   Else
      If Not SASC_AddValue("ORG_ID", OrgID, ErrMsg) Then Exit Function
   End If
   If Not SASC_AddValue("ORG_STATUS", CODE_STATUS_E, ErrMsg) Then Exit Function
   If Len(m_sOrgLevel) > 0 Then
      If Not SASC_AddValue("ORG_LEVEL", m_sOrgLevel, ErrMsg) Then Exit Function
   End If
   'Call service
   If Not g_SASC.CallService("ORG_GetOrg", g_lTOSearch) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   
   If g_SASC.ReturnCode <> rcOK Then
      ErrMsg = g_SASC.fmtErrMsg
      Exit Function
   End If
   
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   If n > 0 Then
      m_sOrgID = g_SASC.GetValue("ORG_ID")
      m_sOrgCode = g_SASC.GetValue("ORG_CODE")
      m_sOrgSubCode = g_SASC.GetValue("ORG_SUBCODE")
      m_sOrgName = g_SASC.GetValue("ORG_NAME")
      mskOrgCode.Text = Format(m_sOrgCode, "000") & "-" & Format(m_sOrgSubCode, "00")
      txtOrgDesc.Text = m_sOrgName
      GetOrg = True
   Else
      m_sOrgID = ""
      m_sOrgCode = ""
      m_sOrgSubCode = ""
      m_sOrgName = ""
      txtOrgDesc.Text = ""
      ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0036, "หน่วยงาน")
   End If
   RaiseEvent CodeChange
   
   
End Function



Public Function AssignByOrgCode(ByVal OrgCode As String, ByVal OrgDesc As String) As Boolean
   mskOrgCode.Text = OrgCode
   txtOrgDesc.Text = OrgDesc
'   If Not GetOrg(ErrMsg) Then Exit Function
   AssignByOrgCode = True
End Function

Public Function ValidateValue(ByRef sErrMsg As String, ByVal sFieldName As String, Optional ByVal bRequired As Boolean = True) As Boolean
   If Me.IsEmpty Then
      If bRequired Then
         sErrMsg = Format_MSG(MSG_SEC_ERR_0031, sFieldName)
         Exit Function
      End If
   Else
      If Not Me.isValidCode Then
         sErrMsg = Format_MSG(MSG_SEC_ERR_0035, sFieldName)
         Exit Function
      End If
   End If
   ValidateValue = True
End Function
