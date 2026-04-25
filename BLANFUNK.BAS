Attribute VB_Name = "BlandadeFunktioner"
Option Explicit
DefInt A-Z

Public Sub SidGuide(sida, steg, Optional vAllowCancel As Variant)

    SidguideSida = sida
    SidGuideSteg = steg
    Screen.MousePointer = vbHourglass
    Load frmSidguide
    If Not IsMissing(vAllowCancel) Then
        frmSidguide.cmdAvbryt.Enabled = CInt(vAllowCancel)
    End If
    Screen.MousePointer = vbDefault
    frmSidguide.Show vbModal

End Sub

Public Sub UppdateraProj()

    Screen.MousePointer = vbHourglass

    Dim i
    For i = 0 To iSidor - 1
        wpSida(i).Tag = i
    Next

    i = frmProj.outProj.ListIndex
    wpSida(0).FillOutline frmProj.outProj
    If i >= 0 And i < frmProj.outProj.ListCount Then
        frmProj.outProj.ListIndex = i
    Else
        frmProj.outProj.ListIndex = 0
    End If

    frmProj.Caption = LCase(sProjFil)

    Screen.MousePointer = vbDefault

End Sub

Public Function GetIniSection(ByVal Section As String, Optional File As Variant) As String

    Dim s As String * 256
    Dim R As Integer
    
    If IsMissing(File) Then
        File = App.Path & "\" & App.EXEName & ".ini"
    End If
    
    R = GetPrivateProfileString(ByVal Section, ByVal 0&, "", ByVal s, 256, ByVal File)
    If R > 0 Then
        GetIniSection = Left(s, R)
    End If
    
End Function


Public Function GetIniStr(ByVal Section As String, ByVal Entry As String, Optional File As Variant) As String

    Dim s As String * 256
    Dim R As Integer
    
    If IsMissing(File) Then
        File = App.Path & "\" & App.EXEName & ".ini"
    End If
    
    R = GetPrivateProfileString(ByVal Section, ByVal Entry, "", ByVal s, 256, ByVal CStr(File))
    If R > 0 Then
        GetIniStr = Left(s, R)
    End If
    
End Function



Public Sub SparaFil(sFil As String)

    sProjFil = sFil
    Modifierad = False

'    SparaProjekt CurDir & "\" & GetIniStr("SiteWorks", "Projekt", sFil)

    SetIniStr "SiteWorks", "Användare", sAnvändarNamn, sFil
    SetIniStr "SiteWorks", "Titel", sProjTitel, sFil
    SetIniStr "SiteWorks", "WWWKatalog", sWWWKatalog, sFil
    SetIniStr "SiteWorks", "Sidor", CStr(iSidor), sFil
    
    Dim i, j
    
    For i = 0 To iSidor - 1
        SetIniStr "Sida" & CStr(i), "Titel", wpSida(i).Title, sFil
        SetIniStr "Sida" & CStr(i), "Filnamn", wpSida(i).Filename, sFil
        SetIniStr "Sida" & CStr(i), "Mall", wpSida(i).Template, sFil
        If wpSida(i).Parent Is Nothing Then
            SetIniStr "Sida" & CStr(i), "Förälder", "", sFil
        Else
            SetIniStr "Sida" & CStr(i), "Förälder", CStr(wpSida(i).Parent.Tag), sFil
        End If
        For j = 0 To wpSida(i).Fields - 1
'            If wpSida(i).Field(j).FieldType = field_text Then
                SetIniStr "Sida" & CStr(i), wpSida(i).Field(j).Name, wpSida(i).Field(j).Value, sFil
'            End If
        Next
    Next
    
    SetIniStr "SiteWorks", "Kod", SkapaKod(sLösen, sFil), sFil

End Sub

Public Sub ÖppnaFil(sFil As String)

    Dim i
   
    If Dir(sFil) = "" Then
        MsgBox "Kan inte hitta fil: " & sFil, vbExclamation
        Exit Sub
    End If

    If GetIniSection("SiteWorks", sFil) = "" Then
        MsgBox "Felaktig fil: " & sFil, vbExclamation
        Exit Sub
    End If

    If Verifiera(sFil) Then Exit Sub

    'ÖppnaProjekt CurDir & "\" & GetIniStr("SiteWorks", "Projekt", sFil)
    
    Screen.MousePointer = vbHourglass
    
    i = Val(GetIniStr("SiteWorks", "Sidor", sFil))
    If i > 0 Then
        sAnvändarNamn = GetIniStr("SiteWorks", "Användare", sFil)
        sProjTitel = GetIniStr("SiteWorks", "Titel", sFil)
        sWWWKatalog = GetIniStr("SiteWorks", "WWWKatalog", sFil)
        iSidor = i
        ReDim Preserve wpSida(iSidor - 1) As WebPage
        Dim s As String, j
        For i = 0 To iSidor - 1
            Set wpSida(i) = New WebPage
            wpSida(i).Title = GetIniStr("Sida" & CStr(i), "Titel", sFil)
            wpSida(i).Filename = GetIniStr("Sida" & CStr(i), "Filnamn", sFil)
            wpSida(i).Template = GetIniStr("Sida" & CStr(i), "Mall", sFil)
            wpSida(i).Tag = i
            s = GetIniStr("Sida" & CStr(i), "Förälder", sFil)
            If s <> "" Then
                wpSida(Val(s)).AddSubPage wpSida(i)
            End If
            For j = 0 To wpSida(i).Fields - 1
'                If wpSida(i).Field(j).FieldType = FIELD_TEXT Then
                    wpSida(i).Field(j).Value = GetIniStr("Sida" & CStr(i), wpSida(i).Field(j).Name, sFil)
'                    cmbTextfält.AddItem wpSida(i).Field(j).Name
'                    cmbTextfält.ItemData(cmbTextfält.NewIndex) = i
'                End If
'                Debug.Print wpSida(i).Filename & ": " & wpSida(i).Field(j).Name & " = " & wpSida(i).Field(j).Value
            Next
        Next
        Modifierad = False
    Else
        MsgBox "Felaktig fil! (Inga sidor!!!)", vbExclamation
    End If
    
    sProjFil = sFil

    Screen.MousePointer = vbDefault

End Sub

Public Function GetIniSectionList(ByVal Section As String, List() As String, Optional File As Variant)

    Dim i, iCount
    Dim sBuf As String

    sBuf = GetIniSection(Section, File)
    Do While sBuf <> ""
        i = InStr(sBuf, Chr(0))
        ReDim Preserve List(iCount)
        List(iCount) = Left(sBuf, i - 1)
        sBuf = Mid(sBuf, i + 1)
        iCount = iCount + 1
    Loop
    
    GetIniSectionList = iCount

End Function

Public Sub SetIniStr(ByVal Section As String, ByVal Entry As String, ByVal Str As String, Optional File As Variant)

    Dim R
    
    If IsMissing(File) Then
        File = App.Path & "\" & App.EXEName & ".ini"
    End If
    
    R = WritePrivateProfileString(ByVal Section, ByVal Entry, ByVal Str, ByVal File)

End Sub

Public Sub TextBox_Select(txt As TextBox)

    txt.SelStart = 0
    txt.SelLength = Len(txt)

End Sub

Public Sub CenterForm(frm As Form)

    frm.Move (Screen.Width - frm.Width) / 2, (Screen.Height - frm.Height) / 2

End Sub

Public Function ArkivSpara()

    If sProjFil = "" Then
        ArkivSpara = ArkivSparaSom
    Else
        SparaFil sProjFil
    End If

End Function

Public Function ArkivSparaSom()

    Dim i

    With mdiSw
    
        .CDlg.DefaultExt = "sw"
        .CDlg.Filter = "SiteWorks-filer (*.sw)|*.sw|Alla filer (*.*)|*.*"
        .CDlg.Flags = cdlOFNHideReadOnly Or cdlOFNOverwritePrompt
        On Error Resume Next
        .CDlg.ShowSave
        i = Err
        On Error GoTo 0
        If i Then ArkivSparaSom = vbCancel: Exit Function
        
        SparaFil .CDlg.Filename
    End With

End Function

Public Sub ArkivNytt()

    If Modifierad Then
        Dim i
        i = MsgBox("Spara projektet?", vbYesNoCancel Or vbQuestion)
        Select Case i
            Case vbYes
                If ArkivSpara() = vbCancel Then Exit Sub
            Case vbNo
                ' fortsätt
            Case vbCancel
                Exit Sub
        End Select
    End If
    
    i = MsgBox("Vill du skapa ett nytt projekt?", vbQuestion Or vbYesNo)
    If i <> vbYes Then Exit Sub

    For i = 0 To iSidor - 1
        Set wpSida(i) = Nothing
    Next
    
    sLösen = ""
    
    ReDim wpSida(0) As WebPage
    Set wpSida(0) = New WebPage
    iSidor = 1
    
    sProjFil = ""
    
    sWWWKatalog = LCase(CurDir)
    If Right(sWWWKatalog, 1) <> "\" Then
        sWWWKatalog = sWWWKatalog & "\"
    End If
    sAnvändarNamn = "Webmaster"
    frmInst.Command3.Enabled = False
    frmInst.Show vbModal

'    frmSidguide.cmdAvbryt.Enabled = False
    wpSida(0).Filename = "index.htm"
    wpSida(0).Title = "Framsida"
    SidGuide 0, 1, False

'    UppdateraProj

End Sub

Public Sub ArkivÖppna()

    With mdiSw

    Dim i

    If Modifierad Then
        i = MsgBox("Spara projektet?", vbYesNoCancel Or vbQuestion)
        Select Case i
            Case vbYes
                If ArkivSpara() = vbCancel Then Exit Sub
            Case vbNo
                ' fortsätt
            Case vbCancel
                Exit Sub
        End Select
    End If

    .CDlg.Filter = "SiteWorks-filer (*.sw)|*.sw|Alla filer (*.*)|*.*"
    .CDlg.Flags = cdlOFNHideReadOnly Or cdlOFNFileMustExist
    On Error Resume Next
    .CDlg.ShowOpen
    i = Err
    On Error GoTo 0
    If i Then Exit Sub

'    ChDir App.Path + "\neab"
    ÖppnaFil .CDlg.Filename

    If iSidor > 0 Then
        Screen.MousePointer = vbHourglass
        Unload frmProj
        UppdateraProj
'        frmProj.Show
    End If

    End With
    
End Sub

Public Function Verifiera(sFil As String)

    Dim i
    Dim bVerifierad As Boolean
    Dim sKod As String
    Dim sTmp As String
        
    sKod = GetIniStr("SiteWorks", "Kod", sFil)
    If sKod = "" Then
        MsgBox "Gammal ej skyddad fil! Kan inte längre användas..."
        Verifiera = Not bVerifierad
        Exit Function
    End If
        
    If SkapaKod("", sFil) = sKod Then
        sLösen = ""
        bVerifierad = True
    Else
        Do
            sTmp = LCase(HämtaLösen("Ange lösenord:"))
            bVerifierad = (SkapaKod(sTmp, sFil) = sKod)
            If Not bVerifierad Then
                i = MsgBox("Felaktig kod!", vbRetryCancel Or vbCritical)
            End If
        Loop While (i = vbRetry) And (Not bVerifierad)
        If bVerifierad Then
            sLösen = sTmp
        End If
    End If

    Verifiera = Not bVerifierad

End Function

Public Function SkapaKod(sNyckel As String, sFil As String) As String

    Dim i, iSidAntal
    Dim bNyckel() As Byte
    Dim bKod() As Byte

    iSidAntal = Val(GetIniStr("SiteWorks", "Sidor", sFil))
    ReDim bKod(iSidAntal - 1)
    bNyckel = sNyckel
    ReDim Preserve bNyckel(iSidAntal - 1)
    
    If Len(sNyckel) > 0 Then
        For i = Len(sNyckel) To iSidAntal - 1
            bNyckel(i) = bNyckel(i Mod Len(sNyckel)) + i
        Next
    End If

    For i = 0 To iSidAntal - 1
        bKod(i) = ((((Val(GetIniStr("Sida" & CStr(i), "Förälder", sFil)) + i) * i) Xor bNyckel(i))) And &HFF
        If bKod(i) < 33 Then bKod(i) = bKod(i) Or 33
    Next
    
    SkapaKod = bKod

End Function

Public Function HämtaLösen(sCapt As String) As String

    Load frmLösen
    frmLösen.Label1 = sCapt
    frmLösen.Show vbModal
    HämtaLösen = LCase(frmLösen.txtLösen)
    Unload frmLösen

End Function
