VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SortierDatum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'lokale Variable(n) zum Zuweisen der Eigenschaft(en)
Private mvDatum As Date
Public id&
Private mvIndex& 'lokale Kopie
Private mvText$ ' lokale Kopie

' Klasse SortierDatum: Sortierelement nach Datum mit zugehörigem Text, verwendet mit SortierListe
' Index: Position des Elements (setzen)
' 27.9.26: Aufruf in: (kein Aufruf in DateiLese.vbp gefunden)
Public Property Let Index(ByVal vData As Long)
    On Error GoTo fehler
    mvIndex = vData
 Exit Property
fehler:
Select Case FehlerWahl("SortierDatum.Index", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' Index: Position des Elements (lesen)
' Aufruf in: (kein Aufruf in DateiLese.vbp gefunden)
Public Property Get Index() As Long
    On Error GoTo fehler
    Index = mvIndex
 Exit Property
fehler:
Select Case FehlerWahl("SortierDatum.Index", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' zugehöriger Text (setzen)
' Aufruf in: (kein Aufruf in DateiLese.vbp gefunden)
Public Property Let Text(ByVal vData$)
    On Error GoTo fehler
    mvText = vData
 Exit Property
fehler:
Select Case FehlerWahl("SortierDatum.Text", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' zugehöriger Text (lesen)
' Aufruf in: (kein Aufruf in DateiLese.vbp gefunden)
Public Property Get Text() As String
    On Error GoTo fehler
    Text = mvText
 Exit Property
fehler:
Select Case FehlerWahl("SortierDatum.Text", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' Sortiervergleich nach Datum: wahr, wenn dieses Element vor E2 einzuordnen ist
' Aufruf in: SortierListe.Eingrenz
Public Function istKleinerAls(ByRef E2) As Boolean
 On Error GoTo fehler
 If mvDatum < E2.Datum Then
  istKleinerAls = -1
 Else
  istKleinerAls = 0
 End If
 Exit Function
fehler:
Select Case FehlerWahl("SortierDatum.istKleinerAls", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Function

' wahr, wenn sich das Datum von dem in E2 unterscheidet
' Aufruf in: SortierListe.GetItem, SortierListe.sCAdd, SortierListe.SuchItem
Public Function unGleich(ByRef E2) As Boolean
 On Error GoTo fehler
 If mvDatum <> E2.Datum Then unGleich = True
 Exit Function
fehler:
Select Case FehlerWahl("SortierDatum.unGleich", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Function

' Datum (setzen per Set)
' Aufruf in: SortierDatum.istKleinerAls, SortierDatum.unGleich, ZielDBFunktionen.hollabor
Public Property Set Datum(ByVal vData)
    On Error GoTo fehler
    mvDatum = vData
 Exit Property
fehler:
Select Case FehlerWahl("SortierDatum.Datum", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' Datum (lesen)
' Aufruf in: SortierDatum.istKleinerAls, SortierDatum.unGleich, ZielDBFunktionen.hollabor
Public Property Get Datum()
    On Error GoTo fehler
    Datum = mvDatum
 Exit Property
fehler:
Select Case FehlerWahl("SortierDatum.Datum", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' Datum (setzen)
' Aufruf in: SortierDatum.istKleinerAls, SortierDatum.unGleich, ZielDBFunktionen.hollabor
Public Property Let Datum(ByVal vData)
    On Error GoTo fehler
   mvDatum = vData
 Exit Property
fehler:
Select Case FehlerWahl("SortierDatum.Datum", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

