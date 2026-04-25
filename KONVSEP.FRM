VERSION 4.00
Begin VB.Form frmKonvSep 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Konvertera separat dokument"
   ClientHeight    =   2292
   ClientLeft      =   864
   ClientTop       =   1512
   ClientWidth     =   5544
   Height          =   2712
   Left            =   816
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2292
   ScaleWidth      =   5544
   ShowInTaskbar   =   0   'False
   Top             =   1140
   Width           =   5640
   Begin VB.TextBox txtTitel 
      Height          =   288
      Left            =   1320
      TabIndex        =   7
      Top             =   1200
      Width           =   3972
   End
   Begin VB.CommandButton Command2 
      Cancel          =   -1  'True
      Caption         =   "Avbryt"
      Height          =   372
      Left            =   4080
      TabIndex        =   9
      Top             =   1680
      Width           =   1212
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   372
      Left            =   2640
      TabIndex        =   8
      Top             =   1680
      Width           =   1212
   End
   Begin VB.CommandButton cmdSökTill 
      Caption         =   "..."
      Height          =   288
      Left            =   4920
      TabIndex        =   5
      Top             =   720
      Width           =   372
   End
   Begin VB.TextBox txtTill 
      Height          =   288
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   720
      Width           =   3492
   End
   Begin VB.TextBox txtFrån 
      Height          =   288
      Left            =   1320
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   240
      Width           =   3492
   End
   Begin VB.CommandButton cmdSökFrån 
      Caption         =   "..."
      Height          =   288
      Left            =   4920
      TabIndex        =   2
      Top             =   240
      Width           =   372
   End
   Begin VB.Label Label2 
      Caption         =   "&Titel:"
      Height          =   192
      Index           =   3
      Left            =   240
      TabIndex        =   6
      Top             =   1248
      Width           =   972
   End
   Begin MSComDlg.CommonDialog CDlg 
      Left            =   240
      Top             =   1680
      _version        =   65536
      _extentx        =   677
      _extenty        =   677
      _stockprops     =   0
      cancelerror     =   -1  'True
   End
   Begin VB.Label Label2 
      Caption         =   "&Till:"
      Height          =   192
      Index           =   0
      Left            =   240
      TabIndex        =   3
      Top             =   768
      Width           =   972
   End
   Begin VB.Label Label2 
      Caption         =   "&Från:"
      Height          =   192
      Index           =   4
      Left            =   240
      TabIndex        =   0
      Top             =   288
      Width           =   972
   End
End
Attribute VB_Name = "frmKonvSep"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt H-I
DefStr S
DefLng L
DefVar V

Dim sFrån, sTill
Dim Mall As typeMall

Private Sub cmdSökFrån_Click()

    Dim i

    CDlg.DefaultExt = ""
    CDlg.Filename = ""
    CDlg.DialogTitle = "Konvertera från"
    CDlg.Filter = "Godkända filer|*.doc;*.xls;*.rtf|MS Word (*.doc)|*.doc|MS Excel (*.xls)|*.xls|RTF (*.rtf)|*.rtf|Alla filer (*.*)|*.*"
    On Error Resume Next
    CDlg.ShowOpen
    i = Err
    On Error GoTo 0
    If i Then Exit Sub
    sFrån = LCase(CDlg.Filename)
    txtFrån = sFrån

    sTill = sFrån
    While Right(sTill, 1) <> "."
        sTill = Left(sTill, Len(sTill) - 1)
    Wend
    sTill = sTill & "htm"
    txtTill = sTill
    
    txtTitel = CDlg.FileTitle

End Sub

Private Sub cmdSökTill_Click()

    Dim i

    CDlg.Filename = sTill
    CDlg.DefaultExt = "htm"
    CDlg.DialogTitle = "Konvertera till"
    CDlg.Filter = "HTML-filer (*.htm)|*.htm|Alla filer (*.*)|*.*"
    On Error Resume Next
    CDlg.ShowSave
    i = Err
    On Error GoTo 0
    If i Then Exit Sub
    sTill = LCase(CDlg.Filename)

    txtTill = sTill

End Sub

Private Sub Command1_Click()

    Dim wp As New WebPage
    
    wp.Title = txtTitel
    wp.Filename = sTill
    wp.Template = "separat.mal"
    wp.Field(0).Value = sFrån
    Hide
    SkapaSida wp
    
    Unload Me

End Sub

Private Sub Command2_Click()

    Unload Me

End Sub

Private Sub Form_Load()

    sFrån = ""
    sTill = ""

    CenterForm Me

    CDlg.Flags = cdlOFNHideReadOnly Or cdlOFNFileMustExist Or cdlOFNOverwritePrompt

    Dim sTemplate As String ', hFile, sLine As String
    If Dir(sMallKatalog, vbDirectory) <> "" Then
        sTemplate = Dir(sMallKatalog & "separat.mal")
        If sTemplate <> "" Then
            With Mall
                .sFil = sTemplate
                .sNamn = GetIniStr("Mall", "Namn", sMallKatalog & .sFil)
                .iType = Val(GetIniStr("Mall", "Typ", sMallKatalog & .sFil))
                
                If .iType <> 4 Then
                    GoTo FL_Err
                End If
            End With
        Else
            GoTo FL_Err
        End If
    Else
        GoTo FL_Err
    End If
    
    Exit Sub
    
FL_Err:
    txtFrån.Enabled = False
    txtTill.Enabled = False
    cmdSökFrån.Enabled = False
    cmdSökTill.Enabled = False
    txtTitel.Enabled = False
    Command1.Enabled = False
    MsgBox "Kan inte hitta mall för konvertering av separata filer!"
    
End Sub


Private Sub txtTill_Change()
   
    ConvertChar sTill, "å", "a"
    ConvertChar sTill, "ä", "a"
    ConvertChar sTill, "ö", "o"
    
    txtTill = sTill

    TextBox_Select txtTill

End Sub

