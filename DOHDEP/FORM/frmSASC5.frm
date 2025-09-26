VERSION 5.00
Object = "{D2A89466-FC7D-4131-B447-ADBFB8A218C5}#77.3#0"; "SASc5CLI.ocx"
Begin VB.Form frmSASC5 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "frmSASC"
   ClientHeight    =   3195
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin SASc5CLI.SASc_5 SASc_51 
      Left            =   1440
      Top             =   945
      _ExtentX        =   847
      _ExtentY        =   847
   End
End
Attribute VB_Name = "frmSASC5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Unload(Cancel As Integer)
   Set frmSASC5 = Nothing
End Sub


