VERSION 4.00
Begin VB.Form frmLösen 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lösenord"
   ClientHeight    =   1536
   ClientLeft      =   996
   ClientTop       =   2376
   ClientWidth     =   4008
   ControlBox      =   0   'False
   Height          =   1956
   Left            =   948
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1536
   ScaleWidth      =   4008
   ShowInTaskbar   =   0   'False
   Top             =   2004
   Width           =   4104
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   372
      Left            =   1440
      TabIndex        =   2
      Top             =   960
      Width           =   1092
   End
   Begin VB.TextBox txtLösen 
      Height          =   288
      Left            =   240
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   480
      Width           =   3492
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Ange lösenord:"
      Height          =   252
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   3492
   End
End
Attribute VB_Name = "frmLösen"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdOK_Click()

    Hide

End Sub


Private Sub Form_Load()

    CenterForm Me
    
End Sub


