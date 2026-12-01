VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SortierMedi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'lokale Variable(n) zum Zuweisen der Eigenschaft(en)
Private mvMedi$
Public glib%, metf%, gluci%, shglin%, glit%, dpp4%, glp1%, sglt2%, sonstad%, insart%, InS%, anal%, puzu%
Private mvIndex& 'lokale Kopie
' Klasse SortierMedi (SortierMedplan): Sortierelement nach Medikamentenname (medi), verwendet mit SortierListe
' Index: Position des Elements (setzen)
' 27.9.26: Aufruf in: (kein Aufruf in DateiLese.vbp gefunden)
Public Property Let Index(ByVal vData As Long)
    On Error GoTo fehler
    mvIndex = vData
 Exit Property
fehler:
Select Case FehlerWahl("SortierMedi.Index", , , Array("FNr", FNr))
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
Select Case FehlerWahl("SortierMedi.Index", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' Sortiervergleich nach Medikament: wahr, wenn dieses Element vor E2 einzuordnen ist
' Aufruf in: SortierListe.Eingrenz
Public Function istKleinerAls(ByRef E2) As Boolean
 On Error GoTo fehler
 If mvMedi < E2.medi Then
  istKleinerAls = True
 Else
  istKleinerAls = False
 End If
 Exit Function
fehler:
Select Case FehlerWahl("SortierMedi.istKleinerAls", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Function

' wahr, wenn sich das Medikament von dem in E2 unterscheidet
' Aufruf in: SortierListe.GetItem, SortierListe.sCAdd, SortierListe.SuchItem
Public Function unGleich(ByRef E2) As Boolean
 On Error GoTo fehler
 If mvMedi <> E2.medi Then unGleich = True
 Exit Function
fehler:
Select Case FehlerWahl("SortierMedi.unGleich", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Function

' Medikament (setzen per Set)
' Aufruf in: Importiere.medartenhier, SortierMedi.istKleinerAls, SortierMedi.unGleich
Public Property Set medi(ByVal vData)
    On Error GoTo fehler
    mvMedi = vData
 Exit Property
fehler:
Select Case FehlerWahl("SortierMedi.medi", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' Medikament (lesen)
' Aufruf in: Importiere.medartenhier, SortierMedi.istKleinerAls, SortierMedi.unGleich
Public Property Get medi()
    On Error GoTo fehler
    medi = mvMedi
 Exit Property
fehler:
Select Case FehlerWahl("SortierMedi.medi", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

' Medikament (setzen)
' Aufruf in: Importiere.medartenhier, SortierMedi.istKleinerAls, SortierMedi.unGleich
Public Property Let medi(ByVal vData)
    On Error GoTo fehler
   mvMedi = vData
 Exit Property
fehler:
Select Case FehlerWahl("SortierMedi.medi", , , Array("FNr", FNr))
 Case vbAbort: ProgEnde
 Case vbRetry: Resume
 Case vbIgnore: Resume Next
End Select
End Property

