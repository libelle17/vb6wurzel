Attribute VB_Name = "Fehlerbehandlung"
Option Explicit
' 1.12.26: gemeinsame Fehlerbehandlung (FehlerWahl) fuer alle VB6-Projekte unter Programmierung

' 1.12.26: Fehlerdialog fuer Fehlerbehandlungen mit Abbrechen/Wiederholen/Ignorieren wie in den uebrigen Fehlerbehandlungen, damit
' man im Debugger mit Wiederholen (Resume) wieder an die fehlerhafte Zeile kommt; Aufruf direkt nach der Fehlermarke:
'   Select Case FehlerWahl("Modul.Prozedur")
'    Case vbRetry: Resume
'    Case vbIgnore: Resume Next
'   End Select ' FehlerWahl(...)
'   ... danach die bisherige Abbruchbehandlung
' bzw. (1.12.26 per Skript in die bisherigen MsgBox-Fehlerbehandlungen eingesetzt, Abbrechen wie bisher mit ProgEnde, das in
' Lese5.frm Lese.ProgEnde ist, sonst QuelleDB.ProgEnde = End):
'   Select Case FehlerWahl("Modul.Prozedur"[, , , Array("FNr", FNr)])
'    Case vbAbort: ProgEnde
'    Case vbRetry: Resume
'    Case vbIgnore: Resume Next
'   End Select
' nurIDE: in der kompilierten exe ohne Dialog (Rueckgabe vbAbort), fuer Zusatzangaben, die dort weiter still wegfallen sollen
' (Laufzettel, Notfall-Laufzettel, Brief); ohneIgnorieren: nur Wiederholen/Abbrechen (Vorgabe Abbrechen, auch im Nachtlauf, s.
' vonMo.MsgBox), z.B. bei Schreibzugriffen; werte: Array("Name1", Wert1, "Name2", Wert2, ...) fuer die Meldung (z.B.
' Schleifenvariablen); ohne Fehler (Err.Number = 0, Fehlermarke im normalen Ablauf erreicht) Rueckgabe 0 ohne Dialog (weder
' Abbrechen noch Wiederholen/Ignorieren); Err bleibt erhalten (Err.Description fuer die Abbruchbehandlung, Err.Raise zum
' Weiterreichen). In der IDE haelt "Wiederholen" am Ende dieser Funktion an (Debug.Assert): mit F8 weiter ueber Resume zur
' fehlerhaften Zeile, dort Variablen/Code aendern; ein Haltepunkt auf der MsgBox-Zeile hier faengt alle Fehlerbehandlungen ab
' (Aufrufliste Strg+L zeigt die Stelle).
' 1.12.26: aus Dateilesen\Haupt.bas hierher verschoben, damit auch die gemeinsamen ..\-Module (in vielen Projekten) es nutzen
' koennen; jedes Projekt, das ein Modul mit FehlerWahl-Aufrufen enthaelt, braucht dieses Modul in seiner .vbp
' Aufruf in: Fehlerbehandlungen fast aller Module und Formulare (Ort jeweils "Modul.Prozedur")
Public Function FehlerWahl(ByVal Ort$, Optional ByVal nurIDE%, Optional ByVal ohneIgnorieren%, Optional werte As Variant) As VbMsgBoxResult
 Dim nr&, dll&, src$, des$, antw As VbMsgBoxResult, knoepfe As VbMsgBoxStyle, erkl$, wTxt$, i&
 nr = Err.Number: dll = Err.LastDllError: src = Err.Source: des = Err.Description
 FehlerWahl = vbAbort
 If nr = 0 Then FehlerWahl = 0: Exit Function
 If nurIDE And App.LogMode <> 0 Then GoTo raus
 If ohneIgnorieren Then
  knoepfe = vbRetryCancel Or vbDefaultButton2 Or vbExclamation
  erkl = "Wiederholen = Zeile erneut ausführen, Abbrechen = abbrechen"
 Else
  knoepfe = vbAbortRetryIgnore Or vbExclamation
  erkl = "Abbrechen = abbrechen, Wiederholen = Zeile erneut ausführen, Ignorieren = mit der nächsten Zeile fortfahren"
 End If ' ohneIgnorieren Then
 If App.LogMode = 0 Then erkl = erkl & vbCrLf & "(IDE: Wiederholen hält in FehlerWahl an, dann mit F8 zur fehlerhaften Zeile)"
 If Not IsMissing(werte) Then
  On Error Resume Next ' Err ist oben gesichert und wird unten wiederhergestellt
  If IsArray(werte) Then
   For i = LBound(werte) To UBound(werte) Step 2
    wTxt = wTxt & IIf(LenB(wTxt) = 0, "", ", ") & werte(i)
    If i < UBound(werte) Then wTxt = wTxt & " = " & werte(i + 1)
   Next i
  Else
   wTxt = "" & werte
  End If ' IsArray(werte) Then
  On Error GoTo 0
 End If ' Not IsMissing(werte) Then
 antw = MsgBox("Ort: " & Ort & vbCrLf & "ErrNr: " & nr & vbCrLf & "LastDLLError: " & dll & vbCrLf & "Source: " & src & vbCrLf & "Description: " & des & _
  IIf(LenB(wTxt) = 0, "", vbCrLf & "Werte: " & wTxt) & vbCrLf & vbCrLf & erkl, knoepfe, "Aufgefangener Fehler in " & Ort & "/" & App.Path)
 If antw = vbRetry Or antw = vbIgnore Then FehlerWahl = antw
raus:
 Err.Number = nr: Err.Source = src: Err.Description = des
 If antw = vbRetry And App.LogMode = 0 Then Debug.Assert False ' IDE: hier angehalten -> F8 fuehrt ueber Resume zur fehlerhaften Zeile
End Function ' FehlerWahl
