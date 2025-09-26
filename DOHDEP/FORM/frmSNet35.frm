VERSION 5.00
Object = "{F23ACF9E-A336-4455-98AA-9398131753A8}#1.3#0"; "DTMAdmin.ocx"
Object = "{B750E518-2B33-43CE-ACFC-35C4A52CD9EE}#3.0#0"; "DTMClient.ocx"
Begin VB.Form frmSNet35 
   Caption         =   "Form1"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin DTMClient.DTMC DTMC1 
      Left            =   3090
      Top             =   1305
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin DTMAdmin.DTMA DTMA1 
      Left            =   1050
      Top             =   1305
      _ExtentX        =   847
      _ExtentY        =   847
   End
End
Attribute VB_Name = "frmSNet35"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
