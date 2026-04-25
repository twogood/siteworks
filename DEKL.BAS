Attribute VB_Name = "Deklarationer"
'
' Versionshistorik...
'
' 0.99-12   950702  Kan skyddas med lösenord mm
' 0.99-13   960703  Kopierar bilder som hör till mall
'                   Visar % vid konvertering
'                   Fixade bug med konvertering av inlagda OLE-objekt
'                   Alla kolumnbredder sätts
'                   Förbättrade varning vid sammansatta kolumner
' 0.99-14   960704  Tog bort falskalarm för sammansatta kolumner
'                   Fixade så att man kan arbeta mellan enheter för mallfiler
' 0.99-15   960704  Lade till hantering av fel 31028 på andra stället i RtfConvDoc
' 0.99-16   960705  Snart klar! Ordnade så att tidigare startat program aktiveras om man försöker starta igen
'
Option Explicit
DefInt A-Z

Global Const FIELD_TEXT = 1
Global Const FIELD_LIST = 2
Global Const FIELD_MENU = 3

Global VerStr As String '= "0.99 beta rev 15 (960704)"
'Global Const MallKatalog = "c:\vb\_sw_\mallar\"
Global sMallKatalog As String, sProjFil As String

Global Modifierad As Boolean
Global sAnvändarNamn As String, sProjTitel As String, sWWWKatalog As String
Global sLösen As String
Global wpSida() As WebPage, iSidor
Global SidguideSida, SidGuideSteg, KonvDokCancel

Type typeFält
'    iType As Integer
    sNamn As String
'    sFil As String
    sData As String
End Type

Type typeMall
    sNamn As String
    sFil As String
    iType As Integer
End Type

Declare Function GetPrivateProfileString Lib "Kernel" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Integer, ByVal lpFileName As String) As Integer
Declare Function WritePrivateProfileString Lib "Kernel" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lplFileName As String) As Integer
