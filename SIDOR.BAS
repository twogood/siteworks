Attribute VB_Name = "Sidhantering"
Option Explicit
DefInt A-Z

'Dim sSenasteHtml As String
'

Public Sub SkapaSida(wp As WebPage)
    
    Screen.MousePointer = vbHourglass
    
    Dim hFile, sTmp As String, sBuf As String, i, j, k
    
    hFile = FreeFile
    
    KopieraMallFiler wp.Template
    
    sTmp = sMallKatalog & GetIniStr("Mall", "Fil", sMallKatalog & wp.Template)
    Open sTmp For Input As #hFile
        sBuf = Input(LOF(hFile), #hFile)
    Close #hFile
    
    Open App.Path & "\~conv.htm" For Output As #hFile
'    Open sWWWKatalog & wp.Filename For Output As #hFile
    
    i = InStr(sBuf, "<!-- SITEWORKS:")
    While i
        Print #hFile, Left(sBuf, i - 1);
        i = i + 15
        j = InStr(i, sBuf, "-->")
        sTmp = RTrim(Mid(sBuf, i, j - i))
        
        i = InStr(sTmp, "=")
        If i Then        ' namn=typ
'            Debug.Print sTmp
            For k = 0 To wp.Fields - 1
                If LCase(Left(sTmp, i - 1)) = wp.Field(k).Name Then
                    If wp.Field(k).FieldType = FIELD_TEXT And wp.Field(k).Value <> "" Then
                        sTmp = wp.Field(k).GetData
                        If sTmp = "" Then
                            GoTo SS_Slut
                        Else
                            Print #hFile, sTmp;
                        End If
                    ElseIf wp.Field(k).FieldType = FIELD_MENU Then
                        SparaMeny hFile, wp, wp.Field(k).Value
                    End If
                End If
            Next
        Else
            Select Case LCase(sTmp)
                Case "parent"
                    If Not wp.Parent Is Nothing Then Print #hFile, wp.Parent.HtmlLink;
                Case "user"
                    Print #hFile, sAnvändarNamn;
                Case "title"
                    Print #hFile, wp.Title;
                Case "date"
                    Print #hFile, Date;
                Case "time"
                    Print #hFile, Time;
'                Case "version"
'                    Print #hFile, VER_STR & " för Norrköping Energi";
                Case "program"
                    Print #hFile, "SiteWorks v" & VerStr & " för Norrköping Energi";
                    
'                Case "subpages"
'                    Print #hFile, "<P>"
'                    For k = 0 To wp.SubPages - 1
'                        sTmp = wp.SubPage(k).HtmlLink
'                        ConvertChar sTmp, " ", "&nbsp;"
'                        Print #hFile, "<FONT SIZE=+2>" & sTmp & "</FONT>&nbsp;&nbsp; ";
'                    Next
'                    Print #hFile, "</P>"
                    
                ' denna ska finnas på framsidan
                Case "subpagetree"
                    For k = 0 To wp.SubPages - 1
                        Print #hFile, "<P><FONT SIZE=+2>" & wp.SubPage(k).HtmlLink & "</FONT>&nbsp;&nbsp;<BR>";
                        For i = 0 To wp.SubPage(k).SubPages - 1
                            Print #hFile, "<FONT SIZE=-1>" & wp.SubPage(k).SubPage(i).HtmlLink & "</FONT>&nbsp;&nbsp; ";
                        Next
                        Print #hFile, "</P>";
                    Next
                    
                Case Else
                    Print #hFile, "<-- Okänt SiteWorks-kommando: " & sTmp & " -->"
            End Select
        End If
        
        sBuf = Mid(sBuf, j + 3)
        i = InStr(sBuf, "<!-- SITEWORKS:")
    Wend
    Print #hFile, sBuf;
    Close #hFile: hFile = 0
    
    On Error Resume Next
    Kill sWWWKatalog & wp.Filename
    On Error GoTo 0
    If InStr(wp.Filename, "\") > 0 Then
        FileCopy App.Path & "\~conv.htm", wp.Filename
    Else
        FileCopy App.Path & "\~conv.htm", sWWWKatalog & wp.Filename
    End If
    
SS_Slut:
    If hFile > 0 Then Close #hFile
    Screen.MousePointer = vbDefault

End Sub


Public Sub SparaMeny(hFile, wp As WebPage, sMenyMall As String)

    Dim iAntal, i, j
    Dim sRadStart As String, sRadSlut As String
    Dim sLäggTill As String, sTaBort As String
    Dim sMitten As String
    
    If sMenyMall = "" Then
        MsgBox "Du måste ha valt en menymall till sidan " & Chr(34) & wp.Title & Chr(34) & vbCrLf & "(Ingen meny kommer med på denna sida)", vbExclamation
        Exit Sub
    End If
    
    KopieraMallFiler "meny\" & sMenyMall
    
    iAntal = Val(GetIniStr("Mall", "Antal", sMallKatalog & "meny\" & sMenyMall))
    
    If iAntal = 0 Then Stop
    
    Print #hFile, GetIniStr("Meny", "Start", sMallKatalog & "meny\" & sMenyMall);
    
    If iAntal = -1 Then
        sRadStart = GetIniStr("Meny", "RadStart", sMallKatalog & "meny\" & sMenyMall)
        sRadSlut = GetIniStr("Meny", "RadSlut", sMallKatalog & "meny\" & sMenyMall)
        sLäggTill = GetIniStr("Meny", "LäggTill", sMallKatalog & "meny\" & sMenyMall)
        sTaBort = GetIniStr("Meny", "TaBort", sMallKatalog & "meny\" & sMenyMall)
        sMitten = GetIniStr("Meny", "Mitten", sMallKatalog & "meny\" & sMenyMall)
        For i = 0 To wp.SubPages - 1
            Print #hFile, sRadStart;
            For j = 1 To i
                Print #hFile, sLäggTill;
            Next
            For j = 1 To (wp.SubPages - i - 1)
                Print #hFile, sTaBort;
            Next
            Print #hFile, sMitten & wp.SubPage(i).HtmlLink & sRadSlut;
        Next
    Else
        If wp.SubPages > iAntal Then
            MsgBox "Denna menymall klarar inte av så här många undersidor!"
            Exit Sub
        End If
        
        For i = 0 To wp.SubPages - 1
            sRadStart = GetIniStr("Meny", "RadStart" & CStr(i + 1), sMallKatalog & "meny\" & sMenyMall)
            sRadSlut = GetIniStr("Meny", "RadSlut" & CStr(i + 1), sMallKatalog & "meny\" & sMenyMall)
            Print #hFile, sRadStart & wp.SubPage(i).HtmlLink & sRadSlut;
        Next
    End If
    
    Print #hFile, GetIniStr("Meny", "Slut", sMallKatalog & "meny\" & sMenyMall);

End Sub

Public Sub KopieraMallFiler(sMall As String)

    Dim i, iFiler
    Dim sFil() As String
    Dim sTmp As String
    
    iFiler = GetIniSectionList("Filer", sFil, sMallKatalog & sMall)
    If iFiler < 1 Then Exit Sub

    sTmp = CurDir
    ChDrive Left(sMallKatalog, 1)
    ChDir sMallKatalog
    On Error Resume Next
    For i = 0 To iFiler - 1
        If Dir(sFil(i)) = "" Then
            MsgBox "Kan inte hitta fil som hör till mall: """ & sFil(i) & """", vbExclamation
        Else
            FileCopy sFil(i), sWWWKatalog & GetIniStr("Filer", sFil(i), sMallKatalog & sMall)
        End If
    Next
    On Error GoTo 0
    ChDrive Left(sTmp, 1)
    ChDir sTmp

End Sub
