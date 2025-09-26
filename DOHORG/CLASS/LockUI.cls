VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLockUI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit
Private mLocked As Boolean
Private m_Form As Form

Public Sub Init(pForm As Form)
   Set m_Form = pForm
End Sub

Public Function LockUI() As Boolean
   If mLocked Then
      LockUI = False
   Else
      If Not (m_Form Is Nothing) Then
         m_Form.Enabled = False
        ' m_Form.MousePointer = vbHourglass
      End If
      Screen.MousePointer = vbHourglass
      mLocked = True
      LockUI = True
   End If
End Function

Public Function UnlockUI()
   If mLocked = False Then
      Exit Function
   Else
      If Not (m_Form Is Nothing) Then
            m_Form.Enabled = True
            'm_Form.MousePointer = vbDefault
      End If
      
      Screen.MousePointer = vbDefault
      mLocked = False
   End If
End Function

Private Sub Class_Initialize()
   mLocked = False
End Sub

Private Sub Class_Terminate()
   Set m_Form = Nothing
   Screen.MousePointer = vbDefault
   If Not (m_Form Is Nothing) Then
         m_Form.MousePointer = vbDefault
   End If
End Sub



