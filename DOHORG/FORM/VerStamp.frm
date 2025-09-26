VERSION 5.00
Object = "{E869F2ED-1305-11D2-A730-00001C1AD1F8}#6.0#0"; "dwvstp36.ocx"
Begin VB.Form frmVerStamp 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Version Verify"
   ClientHeight    =   4830
   ClientLeft      =   1740
   ClientTop       =   2130
   ClientWidth     =   6240
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "VerStamp.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4830
   ScaleWidth      =   6240
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdIgnore 
      Caption         =   "&Ignore"
      Default         =   -1  'True
      Height          =   375
      Left            =   4860
      TabIndex        =   4
      Top             =   660
      Width           =   1215
   End
   Begin VB.ListBox lstConflict 
      Height          =   1035
      Left            =   120
      TabIndex        =   1
      Top             =   390
      Width           =   4425
   End
   Begin VB.TextBox txtDetail 
      BackColor       =   &H8000000F&
      Height          =   2895
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   1800
      Width           =   5955
   End
   Begin VB.CommandButton cmdAbort 
      Cancel          =   -1  'True
      Caption         =   "&Abort"
      Height          =   375
      Left            =   4860
      TabIndex        =   5
      Top             =   1050
      Width           =   1215
   End
   Begin VB.Label lbl 
      AutoSize        =   -1  'True
      Caption         =   "&Incompatible Files"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   150
      Width           =   1260
   End
   Begin VB.Label lbl 
      AutoSize        =   -1  'True
      Caption         =   "Detail description of incompatibilities"
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   1560
      Width           =   2535
   End
   Begin DWVSTP36Lib.VerStamp ctlVerStamp 
      Left            =   5400
      Top             =   150
      SelectFiles     =   "VerStamp.frx":000C
      Slave           =   0   'False
      VerifyMode      =   0
      Delay           =   0   'False
      PathFilter      =   0
      FileFilter      =   0
      FileFilterExt   =   ""
      OtherPaths      =   "C:\Program Files\VideoSoft\Shared Files"
   End
End
Attribute VB_Name = "frmVerStamp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const MODULE_NAME = "frmVerStamp"

Public m_fOK As Boolean

'Version information constants
Const VC_GETALL = -1
Const VC_REFERENCEFILE = 1

'Version conflict constants
Const CF_OLDERFILE = &H1
Const CF_NEWERFILE = &H2
Const CF_OLDERVERSION = &H4
Const CF_NEWERVERSION = &H8
Const CF_SPECIALVERSION = &H10
Const CF_ALWAYSWARN = &H20
Const CF_FILEINMEMORY = &H40
Const CF_FILENOTFOUND = &H80
Const CF_NOVERSIONINFO = &H100
Const CF_FILESIZELARGER = &H200
Const CF_FILESIZESMALLER = &H400
Const CF_NOTINREGISTRY = &H800
Const CF_OLDERTYPELIBVERSION = &H1000
Const CF_NEWERTYPELIBVERSION = &H2000
Const CF_NOTYPELIBVERSION = &H4000
Const CF_OLDERVERSIONSTRING = &H8000
Const CF_NEWERVERSIONSTRING = &H10000

Const VS_FF_DEBUG = &H1&
Const VS_FF_PRERELEASE = &H2&
Const VS_FF_PATCHED = &H4&
Const VS_FF_PRIVATEBUILD = &H8&
Const VS_FF_INFOINFERRED = &H10&
Const VS_FF_SPECIALBUILD = &H20&

'Information and error message strings
Const NOEMBEDDED = "No component files embedded into this EXE"
Const NOSTRING = "No string file info for this language"
Const NOFIXED = "No fixed file info for this file"
Const NOCONFLICT = "No conflicts found"

Const CONFLICT_REFFILENAME = "Reference File Name : "
Const CONFLICT_REFFILEDATE = "Reference File Date : "
Const CONFLICT_REFFILESIZE = "Reference File Size : "
Const CONFLICT_REFFILEVER = "Reference File Version : "
Const CONFLICT_REFGUID = "Reference File GUID : "
Const CONFLICT_REFLCID = "Reference File LCID : "
Const CONFLICT_REFTYPELIBVER = "Reference File TypeLib : "
Const CONFLICT_REFSTRVER = "Reference File String : "
Const CONFLICT_FILENAME = "Conflict File Name : "
Const CONFLICT_FILEDATE = "Actual File Date : "
Const CONFLICT_FILESIZE = "Actual File Size : "
Const CONFLICT_FILEVER = "Actual File Version : "
Const CONFLICT_FILGUID = "Actual File GUID : "
Const CONFLICT_FILLCID = "Actual File TypeLib LCID : "
Const CONFLICT_FILTYPELIBVER = "Actual File TypeLib : "
Const CONFLICT_FILSTRVER = "Actual File String : "
Const CONFLICT_FILEFOUND = "Actual File Found : "
Const CONFLICT_DESCRIPTION = "Description of Conflict : "
Const CONFLICT_FILEINOTHERDIR = "File was also found in the following directories : "
Const CONFLICT_OLDERFILE = "Older file was found (based on file date)."
Const CONFLICT_NEWERFILE = "Newer file was found (based on file date)."
Const CONFLICT_OLDERVERSION = "Older Version was found."
Const CONFLICT_NEWERVERSION = "Newer Version was found."
Const CONFLICT_SPECIALVERSION = "Special Version was found: "
Const CONFLICT_ALWAYSWARN = "Always warn was set for this file."
Const CONFLICT_FILEINMEMORY = "File was found in memory."
Const CONFLICT_FILENOTFOUND = "No matching file was found."
Const CONFLICT_VERINFONOTFOUND = "File does not contain Version Information."
Const CONFLICT_FILESIZELARGER = "Larger size file was found."
Const CONFLICT_FILESIZESMALLER = "Smaller size file was found."
Const CONFLICT_NOTINREGISTRY = "File was not registered in registry."
Const CONFLICT_OLDERTYPELIBVERSION = "Older version found (based on TypeLib Registry entry)."
Const CONFLICT_NEWERTYPELIBVERSION = "Newer version found (based on TypeLib Registry entry)."
Const CONFLICT_NOTYPELIBVERSION = "No TypeLib version information found."
Const CONFLICT_OLDERVERSIONSTRING = "Older version string value found."
Const CONFLICT_NEWERVERSIONSTRING = "Newer version string value found."

Const FF_DEBUG = "Debug"
Const FF_INFOINFERRED = "Infoinferred"
Const FF_PATCHED = "Patched"
Const FF_PRERELEASE = "Prerelease"
Const FF_PRIVATEBUILD = "PrivateBuild"
Const FF_SPECIALBUILD = "SpecialBuild"

Const VI_UNAVAILABLE = "Unavailable"
Const VI_NONE = "None"

Private Type VerConflictType
   ReferenceFile As String
   ReferenceVersion As String
   ReferenceDate As String
   ReferenceDateLowVal As Long
   ReferenceDateHighVal As Long
   ReferenceSize As Long
   ReferenceGUID As String
   ReferenceTypeLibLCID As String
   ReferenceTypeLibVersion As String
   ReferenceVersionString As String
   ReferenceFlags As Long
   ReferenceMiscString As String
   ReferenceMiscLong As String
   ConflictListIndex As Long
End Type

Private Type ConflictListType
   ConflictFile As String
   ConflictVersion As String
   ConflictDate As String
   ConflictDateLowVal As Long
   ConflictDateHighVal As Long
   ConflictSize As Long
   ConflictGUID As String
   ConflictTypeLibLCID As String
   ConflictTypeLibVersion As String
   ConflictVersionString As String
   ConflictFlags As Long
   ConflictFXFlags As Long
   ConflictNext As Long
End Type

Private m_aVerConflictList() As VerConflictType
Private m_nVerConflictList As Long
Private m_aConflictList() As ConflictListType
Private m_nConflictList As Long

'---
Private Const LB_SETTABSTOPS = &H192
Private Const EM_SETTABSTOPS = &HCB
Private Declare Function SendMessageByNum Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Sub Form_Activate()
   On Error Resume Next
   Static fInitialized As Boolean
   
   If fInitialized Then Exit Sub
   fInitialized = True
   
   If lstConflict.ListCount > 0 Then
      lstConflict.ListIndex = 0
   End If
   
   Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
   On Error Resume Next
   Dim ListBoxTabs(0 To 2) As Long
   Dim TextBoxTabs(0 To 2) As Long
   
   ListBoxTabs(0) = 22 * 4
   ListBoxTabs(1) = ListBoxTabs(0) + 22 * 4
   ListBoxTabs(2) = ListBoxTabs(1) + 22 * 4
   TextBoxTabs(0) = 22 * 4
   TextBoxTabs(1) = TextBoxTabs(0) + 22 * 4
   TextBoxTabs(2) = TextBoxTabs(1) + 22 * 4
   
   Me.Move (Screen.Width - Me.Width) \ 2, (Screen.Height - Me.Height) \ 2
   Call SendMessageByNum(lstConflict.hwnd, LB_SETTABSTOPS, 3, VarPtr(ListBoxTabs(0)))
   Call SendMessageByNum(txtDetail.hwnd, EM_SETTABSTOPS, 3, VarPtr(TextBoxTabs(0)))
   
   ctlVerStamp.VerifyMode = vstManualVerify
End Sub

Private Sub ctlVerStamp_FileConflict(ReferenceFile As String, FoundFile As String, Flags As Long, StopVerify As Boolean)
   On Error Resume Next
   Dim s As String
   Dim i As Long
   Dim n As Long
   
   ReDim Preserve m_aVerConflictList(0 To m_nVerConflictList)
   With m_aVerConflictList(m_nVerConflictList)
      .ReferenceFile = ReferenceFile
      .ReferenceVersion = ctlVerStamp.RefVersion
      .ReferenceDate = ctlVerStamp.RefDateString
      .ReferenceDateLowVal = ctlVerStamp.RefDateHigh
      .ReferenceDateHighVal = ctlVerStamp.RefDateLow
      .ReferenceSize = ctlVerStamp.RefSize
      .ReferenceGUID = ctlVerStamp.RefGUID
      .ReferenceTypeLibLCID = ctlVerStamp.RefTypeLibLCID
      .ReferenceTypeLibVersion = get_version_string_from_long(ctlVerStamp.RefTypeLibVersion)
      .ReferenceVersionString = ctlVerStamp.RefVersionString
      .ConflictListIndex = m_nConflictList
   End With
   m_nVerConflictList = m_nVerConflictList + 1
   
   ReDim Preserve m_aConflictList(0 To m_nConflictList)
   With m_aConflictList(m_nConflictList)
      .ConflictFlags = Flags
      If Len(FoundFile) Then
         .ConflictFile = FoundFile
         .ConflictVersion = ctlVerStamp.FoundVersion
         .ConflictDate = ctlVerStamp.FoundDateString
         .ConflictDateLowVal = ctlVerStamp.FoundDateLow
         .ConflictDateHighVal = ctlVerStamp.FoundDateHigh
         .ConflictSize = ctlVerStamp.FoundSize
         .ConflictFXFlags = ctlVerStamp.FoundFlags
         .ConflictVersionString = ctlVerStamp.FoundVersionString
         .ConflictGUID = ctlVerStamp.FoundGUID
         .ConflictTypeLibLCID = ctlVerStamp.FoundTypeLibLCID
         .ConflictTypeLibVersion = get_version_string_from_long(ctlVerStamp.FoundTypeLibVersion)
      End If
      .ConflictNext = -1
   End With
   m_nConflictList = m_nConflictList + 1
   n = ctlVerStamp.OtherCount
   For i = 0 To n - 1
      ReDim Preserve m_aConflictList(0 To m_nConflictList)
      With m_aConflictList(m_nConflictList)
         .ConflictFlags = Flags
         .ConflictFile = ctlVerStamp.OtherFile(i)
         .ConflictVersion = ctlVerStamp.OtherVersion(i)
         .ConflictDate = ctlVerStamp.OtherDateString(i)
         .ConflictDateLowVal = ctlVerStamp.OtherDateLow(i)
         .ConflictDateHighVal = ctlVerStamp.OtherDateHigh(i)
         .ConflictSize = ctlVerStamp.OtherSize(i)
         .ConflictFXFlags = ctlVerStamp.OtherFlags(i)
         .ConflictVersionString = ctlVerStamp.OtherVersionString(i)
         If Len(FoundFile) Then
            .ConflictGUID = ctlVerStamp.FoundGUID
            .ConflictTypeLibLCID = ctlVerStamp.FoundTypeLibLCID
            .ConflictTypeLibVersion = get_version_string_from_long(ctlVerStamp.FoundTypeLibVersion)
         End If
         .ConflictNext = -1
      End With
      m_aConflictList(m_nConflictList - 1).ConflictNext = m_nConflictList
      m_nConflictList = m_nConflictList + 1
   Next
   
   If Flags And CF_FILENOTFOUND Then
      s = ReferenceFile & vbTab & "File not found"
   ElseIf Flags And CF_OLDERFILE Then
      s = ReferenceFile & vbTab & "Older"
   ElseIf Flags And CF_OLDERVERSION Then
      s = ReferenceFile & vbTab & "Older"
   ElseIf Flags And CF_OLDERVERSIONSTRING Then
      s = ReferenceFile & vbTab & "Older"
   ElseIf Flags And CF_NEWERFILE Then
      s = ReferenceFile & vbTab & "Newer"
   ElseIf Flags And CF_NEWERVERSION Then
      s = ReferenceFile & vbTab & "Newer"
   ElseIf Flags And CF_NEWERVERSIONSTRING Then
      s = ReferenceFile & vbTab & "Newer"
   Else
      s = ReferenceFile & vbTab & "Incompatible"
   End If
   lstConflict.AddItem s
End Sub

Private Sub lstConflict_Click()
   On Error Resume Next
   Dim i As Long
   
   i = lstConflict.ListIndex
   If i < 0 Then
      txtDetail = ""
   Else
      txtDetail = get_detail_conflict_info(i)
   End If
End Sub

Private Function get_version_string_from_long(ByVal versionnum As Long) As String
   On Error Resume Next
   Dim high As Long
   Dim low As Long
   
   high = (versionnum And &HFFFF0000) / &H10000
   low = versionnum And &HFFFF&
   
   get_version_string_from_long = high & "." & low
End Function

Private Function get_file_flag_desc(ByVal Flags As Long) As String
   Dim ret As String
   Dim comma As String
   
   comma = ", "
   If Flags And VS_FF_DEBUG Then
      ret = ret & FF_DEBUG & comma
   End If
   If Flags And VS_FF_INFOINFERRED Then
      ret = ret & FF_INFOINFERRED & comma
   End If
   If Flags And VS_FF_PATCHED Then
      ret = ret & FF_PATCHED & comma
   End If
   If Flags And VS_FF_PRERELEASE Then
      ret = ret & FF_PRERELEASE & comma
   End If
   If Flags And VS_FF_PRIVATEBUILD Then
      ret = ret & FF_PRIVATEBUILD & comma
   End If
   If Flags And VS_FF_SPECIALBUILD Then
      ret = ret & FF_SPECIALBUILD & comma
   End If
   If ret <> "" Then
      get_file_flag_desc = Left$(ret, Len(ret) - 2)
   End If
End Function

Private Function get_warnings(ByVal eflags As Long, ByVal delim As String, ByVal fxflags As Long) As String
   Dim s As String
   Dim fbit As Long
   Dim bitcount As Long

   If (eflags = 0) Then
      Exit Function
   End If

   For bitcount = 0 To 16 Step 1
      fbit& = 2 ^ bitcount
      If (fbit And eflags) Then
         Select Case bitcount
            Case 0: 'Older file was found
               s = s & CONFLICT_OLDERFILE & delim
            Case 1: 'Newer file was found
               s = s & CONFLICT_NEWERFILE & delim
            Case 2: 'Older version was found
               s = s & CONFLICT_OLDERVERSION & delim
            Case 3: 'Newer file was found
               s = s & CONFLICT_NEWERVERSION & delim
            Case 4: 'Special version was found
               s = s & CONFLICT_SPECIALVERSION & get_file_flag_desc(fxflags) & delim
            Case 5: 'Always warn was set
               s = s & CONFLICT_ALWAYSWARN & delim
            Case 6: 'File was found in memory
               s = s & CONFLICT_FILEINMEMORY & delim
            Case 7: 'No matching file was found
               s = s & CONFLICT_FILENOTFOUND & delim
            Case 8: 'No version information detected in this file
               s = s & CONFLICT_VERINFONOTFOUND & delim
            Case 9: 'No version information detected in this file
               s = s & CONFLICT_FILESIZELARGER & delim
            Case 10: 'No version information detected in this file
               s = s & CONFLICT_FILESIZESMALLER & delim
            Case 11: 'No version information detected in this file
               s = s & CONFLICT_NOTINREGISTRY & delim
            Case 12: 'older typelib version found
               s = s & CONFLICT_OLDERTYPELIBVERSION & delim
            Case 13: 'newer typelib version found
               s = s & CONFLICT_NEWERTYPELIBVERSION & delim
            Case 14: 'no typelib version found
               s = s & CONFLICT_NOTYPELIBVERSION & delim
            Case 15: 'older version string found
               s = s & CONFLICT_OLDERVERSIONSTRING & delim
            Case 16: 'newer version string found
               s = s & CONFLICT_NEWERVERSIONSTRING & delim
         End Select
      End If
   Next

   get_warnings = s
End Function

Private Function get_detail_conflict_info(ByVal Index As Long) As String
   On Error Resume Next
   Dim eflags As Long
   Dim z As String
   Dim k As Long
   
   k = m_aVerConflictList(Index).ConflictListIndex
   eflags = m_aConflictList(k).ConflictFlags
   
   z = CONFLICT_REFFILEDATE & vbTab & m_aVerConflictList(Index).ReferenceDate & vbCrLf
   z = z & CONFLICT_REFFILESIZE & vbTab & m_aVerConflictList(Index).ReferenceSize & vbCrLf
   z = z & CONFLICT_REFFILEVER & vbTab & m_aVerConflictList(Index).ReferenceVersion & vbCrLf
   
   If eflags And (CF_OLDERTYPELIBVERSION Or CF_NEWERTYPELIBVERSION Or CF_NOTYPELIBVERSION) Then
      z = z & CONFLICT_REFGUID & vbTab & m_aVerConflictList(Index).ReferenceGUID & vbCrLf
      z = z & CONFLICT_REFLCID & vbTab & m_aVerConflictList(Index).ReferenceTypeLibLCID & vbCrLf
      z = z & CONFLICT_REFTYPELIBVER & vbTab & m_aVerConflictList(Index).ReferenceTypeLibVersion & vbCrLf
   End If
   
   If eflags And (CF_OLDERVERSIONSTRING Or CF_NEWERVERSIONSTRING) Then
      z = z & CONFLICT_REFSTRVER & vbTab & m_aVerConflictList(Index).ReferenceVersionString & vbCrLf
   End If
   
   z = z & vbCrLf & CONFLICT_FILEFOUND & vbTab
   
   If eflags And CF_FILENOTFOUND = 0 Then
      z = z & m_aConflictList(k).ConflictFile & vbCrLf
      z = z & CONFLICT_FILEDATE & vbTab & m_aConflictList(k).ConflictDate & vbCrLf
      z = z & CONFLICT_FILESIZE & vbTab & m_aConflictList(k).ConflictSize & vbCrLf
      z = z & CONFLICT_FILEVER & vbTab & m_aConflictList(k).ConflictVersion & vbCrLf
   
      If eflags And (CF_OLDERTYPELIBVERSION Or CF_NEWERTYPELIBVERSION Or CF_NOTYPELIBVERSION) Then
         z = z & CONFLICT_FILGUID & vbTab & m_aConflictList(k).ConflictGUID & vbCrLf
         z = z & CONFLICT_FILLCID & vbTab & m_aConflictList(k).ConflictTypeLibLCID & vbCrLf
         z = z & CONFLICT_FILTYPELIBVER & vbTab & m_aConflictList(k).ConflictTypeLibVersion & vbCrLf
      End If
   
      If eflags And (CF_OLDERVERSIONSTRING Or CF_NEWERVERSIONSTRING) Then
         z = z & CONFLICT_FILSTRVER & vbTab & m_aConflictList(k).ConflictVersionString & vbCrLf
      End If
   End If
   
   z = z & vbCrLf & get_warnings(eflags&, vbCrLf, m_aConflictList(k).ConflictFXFlags)
   k = m_aConflictList(k).ConflictNext
   If k < 0 Then
      get_detail_conflict_info = z
      Exit Function
   End If
   
   z = z & vbCrLf & CONFLICT_FILEINOTHERDIR & vbCrLf
   
   Do
      z = z & vbCrLf & m_aConflictList(k).ConflictFile & vbCrLf
      z = z & CONFLICT_FILEDATE & vbTab & m_aConflictList(k).ConflictDate & vbCrLf
      z = z & CONFLICT_FILESIZE & vbTab & m_aConflictList(k).ConflictSize & vbCrLf
      z = z & CONFLICT_FILEVER & vbTab & m_aConflictList(k).ConflictVersion & vbCrLf
      k = m_aConflictList(k).ConflictNext
   Loop While k > 0
   
   get_detail_conflict_info = z
End Function

Property Get ConflictFilesCount() As Long
   ConflictFilesCount = m_nVerConflictList
End Property

Private Sub cmdIgnore_Click()
   On Error Resume Next
   Screen.MousePointer = vbArrowHourglass
   m_fOK = True
   Me.Hide
End Sub

Private Sub cmdAbort_Click()
   On Error Resume Next
   Screen.MousePointer = vbArrowHourglass
   m_fOK = False
   Me.Hide
End Sub

