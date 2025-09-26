Attribute VB_Name = "modMsgbox"
Option Explicit

Private mResult As Long

Public Function MsgBox(Prompt, _
                        Optional Buttons As VbMsgBoxStyle, _
                        Optional Title As String, _
                        Optional HelpFile, _
                        Optional Context, _
                        Optional haveNewLine = False, _
                        Optional Parent As Form = Nothing) As VbMsgBoxResult
                        
   If haveNewLine Then
      Prompt = Replace(Prompt, "\n", Chr$(13) & Chr$(10))
   End If
   
   frmMsgBox.LetPrompt = CStr(Prompt)
   frmMsgBox.LetStyle = Buttons
   frmMsgBox.LetTitle = Title
   
   If Parent Is Nothing Then
      frmMsgBox.Show vbModal, frmMain
   Else
      frmMsgBox.Show vbModal, Parent
   End If
   
   MsgBox = mResult
                        
End Function

Public Property Let LetResult(pResult As Long)
   mResult = pResult
End Property


