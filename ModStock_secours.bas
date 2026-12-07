Attribute VB_Name = "ModStock"
Option Explicit

' =====================================================================
'  StockScan - Gestion de stock : macros d'échange avec le téléphone
'
'  ImporterJSON        : charge le fichier JSON exporté par l'appli
'  ExporterJSON        : crée un fichier JSON à importer dans l'appli
'  PreparerInventaire  : remplit la feuille Inventaire (articles à compter)
'  AppliquerInventaire : applique les quantités comptées au stock
'
'  Lancement : onglet « Stock » du ruban, double-clic sur les lignes
'  vertes/bleues de la feuille Accueil, ou Alt+F8.
' =====================================================================

Public Const NOM_STOCK As String = "Stock"
Public Const NOM_MVT As String = "Mouvements"
Public Const NOM_INV As String = "Inventaire"

Private Const NB_COL_STOCK As Long = 12
Private Const NB_COL_MVT As Long = 14
Private Const NB_COL_INV As Long = 8
Private Const XL_UP As Long = -4162

' --- état du lecteur JSON ---
Private pTxt As String
Private pPos As Long
Private pLen As Long
Private pBs As Long

' =====================================================================
'  MACROS PUBLIQUES
' =====================================================================

Public Sub ImporterJSON()
    Dim f As Variant, racine As Object, rep As VbMsgBoxResult
    Dim nA As Long, nM As Long, remplacer As Boolean

    f = Application.GetOpenFilename("Fichier JSON (*.json),*.json", , "Fichier JSON exporté par l'application StockScan")
    If VarType(f) = vbBoolean Then Exit Sub

    On Error GoTo Erreur
    Set racine = JsonParse(LireFichierUTF8(CStr(f)))
    If racine Is Nothing Then Err.Raise vbObjectError + 600, , "Fichier vide ou JSON invalide."
    If TypeName(racine) <> "Dictionary" Then Err.Raise vbObjectError + 601, , "Format inattendu (objet JSON attendu)."
    If Not racine.Exists("articles") Then Err.Raise vbObjectError + 602, , "Le fichier ne contient pas de liste « articles » (export StockScan attendu)."

    rep = MsgBox("Remplacer toutes les données du classeur par celles du fichier ?" & vbCrLf & vbCrLf & _
                 "Oui : remplacer le stock et l'historique" & vbCrLf & _
                 "Non : fusionner (mise à jour des articles + ajout des nouveaux mouvements)" & vbCrLf & _
                 "Annuler : ne rien faire", vbYesNoCancel + vbQuestion, "Importer JSON")
    If rep = vbCancel Then Exit Sub
    remplacer = (rep = vbYes)

    Application.ScreenUpdating = False
    nA = EcrireArticles(ObtenirListe(racine, "articles"), remplacer)
    nM = EcrireMouvements(ObtenirListe(racine, "mouvements"), remplacer)
    MarquerAccueil "Dernier import JSON : " & Format$(Now, "dd/mm/yyyy hh:mm") & "  (" & CStr(f) & ")"
    Application.ScreenUpdating = True

    Feuille(NOM_STOCK).Activate
    MsgBox "Import terminé." & vbCrLf & vbCrLf & _
           nA & " article(s) importé(s) / mis à jour" & vbCrLf & _
           nM & " mouvement(s) ajouté(s)", vbInformation, "Importer JSON"
    Exit Sub
Erreur:
    Application.ScreenUpdating = True
    MsgBox "Erreur pendant l'import :" & vbCrLf & Err.Description, vbCritical, "Importer JSON"
End Sub

Public Sub ExporterJSON()
    Dim f As Variant, json As String
    f = Application.GetSaveAsFilename("stock_" & Format$(Now, "yyyy-mm-dd_hhmm") & ".json", _
                                      "Fichier JSON (*.json),*.json", , "Enregistrer le JSON pour l'application")
    If VarType(f) = vbBoolean Then Exit Sub

    On Error GoTo Erreur
    json = ConstruireJSON()
    EcrireFichierUTF8 CStr(f), json
    MarquerAccueil "Dernier export JSON : " & Format$(Now, "dd/mm/yyyy hh:mm") & "  (" & CStr(f) & ")"
    MsgBox "Export terminé :" & vbCrLf & CStr(f) & vbCrLf & vbCrLf & _
           "Sur le téléphone : StockScan > Données > Importer un JSON.", vbInformation, "Exporter JSON"
    Exit Sub
Erreur:
    MsgBox "Erreur pendant l'export :" & vbCrLf & Err.Description, vbCritical, "Exporter JSON"
End Sub

Public Sub PreparerInventaire()
    Dim rep As VbMsgBoxResult, wsS As Worksheet, wsI As Worksheet
    Dim der As Long, arr As Variant, sortie() As Variant
    Dim i As Long, n As Long, seulement As Boolean

    On Error GoTo Erreur
    rep = MsgBox("Préparer la feuille Inventaire uniquement avec les articles marqués « À inventorier » (gommette / carton ouvert) ?" & vbCrLf & vbCrLf & _
                 "Oui : seulement les articles à inventorier" & vbCrLf & _
                 "Non : tous les articles", vbYesNoCancel + vbQuestion, "Préparer l'inventaire")
    If rep = vbCancel Then Exit Sub
    seulement = (rep = vbYes)

    Set wsS = Feuille(NOM_STOCK)
    Set wsI = Feuille(NOM_INV)
    der = DerniereLigne(wsS, 1)
    If der < 2 Then
        MsgBox "Aucun article dans la feuille Stock.", vbExclamation, "Préparer l'inventaire"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    ViderDonnees wsI, NB_COL_INV
    arr = LireBloc(wsS, der, NB_COL_STOCK)
    ReDim sortie(1 To UBound(arr, 1), 1 To NB_COL_INV)
    For i = 1 To UBound(arr, 1)
        If Len(Trim$(CelluleTexte(arr(i, 1)))) > 0 Then
            If (Not seulement) Or UCase$(CelluleTexte(arr(i, 8))) = "OUI" Then
                n = n + 1
                sortie(n, 1) = CelluleTexte(arr(i, 1))
                sortie(n, 2) = CelluleTexte(arr(i, 2))
                sortie(n, 3) = CelluleTexte(arr(i, 3))
                sortie(n, 4) = arr(i, 5)
                sortie(n, 5) = Empty
                sortie(n, 6) = "=IF(E" & (n + 1) & "="""","""",E" & (n + 1) & "-D" & (n + 1) & ")"
                sortie(n, 7) = CelluleTexte(arr(i, 8))
                sortie(n, 8) = ""
            End If
        End If
    Next i
    If n > 0 Then wsI.Range(wsI.Cells(2, 1), wsI.Cells(n + 1, NB_COL_INV)).Value = sortie
    Application.ScreenUpdating = True

    wsI.Activate
    If n = 0 Then
        MsgBox "Aucun article à inventorier.", vbInformation, "Préparer l'inventaire"
    Else
        wsI.Range("E2").Select
        MsgBox n & " article(s) à compter." & vbCrLf & vbCrLf & _
               "Saisis les quantités comptées dans la colonne jaune (E)," & vbCrLf & _
               "puis lance « Appliquer l'inventaire ».", vbInformation, "Préparer l'inventaire"
    End If
    Exit Sub
Erreur:
    Application.ScreenUpdating = True
    MsgBox "Erreur :" & vbCrLf & Err.Description, vbCritical, "Préparer l'inventaire"
End Sub

Public Sub AppliquerInventaire()
    Dim wsI As Worksheet, wsS As Worksheet, wsM As Worksheet
    Dim derI As Long, idx As Object, i As Long, r As Long, rM As Long
    Dim ref As String, compte As Variant, avant As Double, qte As Double
    Dim n As Long, ignores As Long, maintenant As Date

    On Error GoTo Erreur
    Set wsI = Feuille(NOM_INV)
    Set wsS = Feuille(NOM_STOCK)
    Set wsM = Feuille(NOM_MVT)
    derI = DerniereLigne(wsI, 1)
    If derI < 2 Then
        MsgBox "La feuille Inventaire est vide. Lance d'abord « Préparer l'inventaire ».", vbExclamation, "Appliquer l'inventaire"
        Exit Sub
    End If
    If MsgBox("Appliquer les quantités comptées (colonne E) au stock ?" & vbCrLf & _
              "Les lignes sans quantité comptée sont ignorées.", vbOKCancel + vbQuestion, "Appliquer l'inventaire") = vbCancel Then Exit Sub

    Set idx = IndexColonne(wsS, 1, DerniereLigne(wsS, 1))
    rM = DerniereLigneMvt(wsM)
    maintenant = Now
    Application.ScreenUpdating = False

    For i = 2 To derI
        ref = Trim$(CelluleTexte(wsI.Cells(i, 1).Value))
        compte = wsI.Cells(i, 5).Value
        If Len(ref) > 0 And Left$(CelluleTexte(wsI.Cells(i, 8).Value), 7) <> "Appliqu" Then
            If EstNombre(compte) Then
                qte = CDbl(compte)
                If idx.Exists(ref) Then
                    r = idx.Item(ref)
                    avant = NombreCellule(wsS.Cells(r, 5).Value)
                    wsS.Cells(r, 5).Value = qte
                    wsS.Cells(r, 8).Value = "NON"
                    wsS.Cells(r, 9).Value = ""
                    wsS.Cells(r, 11).Value = maintenant

                    rM = rM + 1
                    wsM.Cells(rM, 1).Value = maintenant
                    wsM.Cells(rM, 2).Value = "INVENTAIRE"
                    wsM.Cells(rM, 3).Value = ref
                    wsM.Cells(rM, 4).Value = CelluleTexte(wsS.Cells(r, 2).Value)
                    wsM.Cells(rM, 5).Value = qte
                    wsM.Cells(rM, 6).Value = qte - avant
                    wsM.Cells(rM, 7).Value = avant
                    wsM.Cells(rM, 8).Value = qte
                    wsM.Cells(rM, 13).Value = "Excel"
                    wsM.Cells(rM, 14).Value = "xl-" & Format$(maintenant, "yyyymmddhhmmss") & "-" & i

                    wsI.Cells(i, 8).Value = "Appliqué le " & Format$(maintenant, "dd/mm/yyyy hh:mm")
                    n = n + 1
                Else
                    wsI.Cells(i, 8).Value = "Référence absente du stock"
                    ignores = ignores + 1
                End If
            ElseIf Not IsEmpty(compte) Then
                wsI.Cells(i, 8).Value = "Quantité invalide"
                ignores = ignores + 1
            End If
        End If
    Next i
    Application.ScreenUpdating = True

    MsgBox n & " article(s) mis à jour dans le stock." & _
           IIf(ignores > 0, vbCrLf & ignores & " ligne(s) ignorée(s) (voir colonne Statut).", ""), _
           vbInformation, "Appliquer l'inventaire"
    Exit Sub
Erreur:
    Application.ScreenUpdating = True
    MsgBox "Erreur :" & vbCrLf & Err.Description, vbCritical, "Appliquer l'inventaire"
End Sub

' --- Boutons du ruban (onglet « Stock ») ---
Public Sub Rb_ImporterJSON(control As Object)
    ImporterJSON
End Sub

Public Sub Rb_ExporterJSON(control As Object)
    ExporterJSON
End Sub

Public Sub Rb_PreparerInventaire(control As Object)
    PreparerInventaire
End Sub

Public Sub Rb_AppliquerInventaire(control As Object)
    AppliquerInventaire
End Sub

' =====================================================================
'  ÉCRITURE DANS LES FEUILLES
' =====================================================================

Private Function ClesArticle() As Variant
    ClesArticle = Array("ref", "designation", "emplacement", "unite", "stock", "seuil", _
                        "qteCarton", "aInventorier", "gommette", "codes", "dernierMvt", "notes")
End Function

Private Function EcrireArticles(ByVal liste As Collection, ByVal remplacer As Boolean) As Long
    Dim ws As Worksheet, idx As Object, art As Variant, cles As Variant
    Dim v As Variant, r As Long, der As Long, n As Long, j As Long
    Dim ref As String, existe As Boolean

    Set ws = Feuille(NOM_STOCK)
    If remplacer Then ViderDonnees ws, NB_COL_STOCK
    FormaterTexte ws, Array(1, 2, 3, 4, 8, 9, 10, 12)
    der = DerniereLigne(ws, 1)
    Set idx = IndexColonne(ws, 1, der)
    cles = ClesArticle()

    For Each art In liste
        If TypeName(art) = "Dictionary" Then
            ref = Trim$(Texte(Champ(art, "ref")))
            If Len(ref) > 0 Then
                existe = idx.Exists(ref)
                If existe Then
                    r = idx.Item(ref)
                Else
                    der = der + 1
                    r = der
                    idx.Add ref, r
                End If
                v = LigneArticle(art)
                If existe Then
                    ' fusion : on ne remplace que les champs présents dans le fichier
                    For j = 1 To NB_COL_STOCK
                        If art.Exists(cles(j - 1)) Then ws.Cells(r, j).Value = v(j)
                    Next j
                Else
                    ws.Range(ws.Cells(r, 1), ws.Cells(r, NB_COL_STOCK)).Value = v
                End If
                n = n + 1
            End If
        End If
    Next art
    EcrireArticles = n
End Function

Private Function LigneArticle(ByVal art As Object) As Variant
    Dim v(1 To 12) As Variant
    v(1) = Texte(Champ(art, "ref"))
    v(2) = Texte(Champ(art, "designation"))
    v(3) = Texte(Champ(art, "emplacement"))
    v(4) = Texte(Champ(art, "unite"))
    v(5) = Nombre(Champ(art, "stock"), 0)
    v(6) = Nombre(Champ(art, "seuil"), Empty)
    v(7) = Nombre(Champ(art, "qteCarton"), Empty)
    v(8) = OuiNon(Champ(art, "aInventorier"), "NON")
    v(9) = Texte(Champ(art, "gommette"))
    v(10) = Texte(Champ(art, "codes"))
    v(11) = DateIso(Champ(art, "dernierMvt"))
    v(12) = Texte(Champ(art, "notes"))
    LigneArticle = v
End Function

Private Function EcrireMouvements(ByVal liste As Collection, ByVal remplacer As Boolean) As Long
    Dim ws As Worksheet, ids As Object, desig As Object, m As Variant
    Dim donnees() As Variant, id As String, ref As String
    Dim n As Long, r0 As Long, der As Long

    Set ws = Feuille(NOM_MVT)
    If remplacer Then ViderDonnees ws, NB_COL_MVT
    FormaterTexte ws, Array(2, 3, 4, 9, 10, 11, 12, 13, 14)
    der = DerniereLigneMvt(ws)
    Set ids = IndexColonne(ws, 14, der)
    Set desig = IndexDesignations()
    If liste.Count = 0 Then Exit Function

    ReDim donnees(1 To liste.Count, 1 To NB_COL_MVT)
    For Each m In liste
        If TypeName(m) = "Dictionary" Then
            id = Trim$(Texte(Champ(m, "id")))
            If Len(id) = 0 Then id = "imp-" & Format$(Now, "yyyymmddhhmmss") & "-" & (n + 1)
            If Not ids.Exists(id) Then
                ids.Add id, 1
                n = n + 1
                ref = Texte(Champ(m, "ref"))
                donnees(n, 1) = DateIso(Champ(m, "date"))
                donnees(n, 2) = UCase$(Texte(Champ(m, "type")))
                donnees(n, 3) = ref
                donnees(n, 4) = Texte(Champ(m, "designation"))
                If Len(donnees(n, 4)) = 0 Then
                    If desig.Exists(ref) Then donnees(n, 4) = desig.Item(ref)
                End If
                donnees(n, 5) = Nombre(Champ(m, "qte"), Empty)
                donnees(n, 6) = Nombre(Champ(m, "delta"), Empty)
                donnees(n, 7) = Nombre(Champ(m, "stockAvant"), Empty)
                donnees(n, 8) = Nombre(Champ(m, "stockApres"), Empty)
                donnees(n, 9) = Texte(Champ(m, "lot"))
                donnees(n, 10) = Texte(Champ(m, "serie"))
                donnees(n, 11) = OuiNon(Champ(m, "cartonOuvert"), "")
                donnees(n, 12) = Texte(Champ(m, "code"))
                donnees(n, 13) = Texte(Champ(m, "source"))
                donnees(n, 14) = id
            End If
        End If
    Next m
    If n = 0 Then Exit Function

    r0 = der + 1
    ws.Range(ws.Cells(r0, 1), ws.Cells(r0 + n - 1, NB_COL_MVT)).Value = donnees
    EcrireMouvements = n
End Function

Private Sub MarquerAccueil(ByVal txt As String)
    On Error Resume Next
    ThisWorkbook.Worksheets("Accueil").Range("B22").Value = txt
End Sub

' =====================================================================
'  CONSTRUCTION DU JSON (Excel -> téléphone)
' =====================================================================

Private Function ConstruireJSON() As String
    Dim ws As Worksheet, der As Long, arr As Variant, i As Long, n As Long
    Dim parts() As String, sArt As String, sMvt As String, s As String

    ' ---- articles ----
    Set ws = Feuille(NOM_STOCK)
    der = DerniereLigne(ws, 1)
    If der >= 2 Then
        arr = LireBloc(ws, der, NB_COL_STOCK)
        ReDim parts(1 To UBound(arr, 1))
        n = 0
        For i = 1 To UBound(arr, 1)
            If Len(Trim$(CelluleTexte(arr(i, 1)))) > 0 Then
                s = "{""ref"":" & JStr(Trim$(CelluleTexte(arr(i, 1))))
                s = s & ",""designation"":" & JStr(CelluleTexte(arr(i, 2)))
                s = s & ",""emplacement"":" & JStr(CelluleTexte(arr(i, 3)))
                s = s & ",""unite"":" & JStr(CelluleTexte(arr(i, 4)))
                s = s & ",""stock"":" & JNum(arr(i, 5), "0")
                s = s & ",""seuil"":" & JNum(arr(i, 6), "null")
                s = s & ",""qteCarton"":" & JNum(arr(i, 7), "null")
                s = s & ",""aInventorier"":" & JBool(arr(i, 8))
                s = s & ",""gommette"":" & JStr(CelluleTexte(arr(i, 9)))
                s = s & ",""codes"":" & JListe(CelluleTexte(arr(i, 10)))
                s = s & ",""dernierMvt"":" & JDate(arr(i, 11))
                s = s & ",""notes"":" & JStr(CelluleTexte(arr(i, 12)))
                s = s & "}"
                n = n + 1
                parts(n) = s
            End If
        Next i
        If n > 0 Then
            ReDim Preserve parts(1 To n)
            sArt = Join(parts, "," & vbLf)
        End If
    End If

    ' ---- mouvements ----
    Set ws = Feuille(NOM_MVT)
    der = DerniereLigneMvt(ws)
    If der >= 2 Then
        arr = LireBloc(ws, der, NB_COL_MVT)
        ReDim parts(1 To UBound(arr, 1))
        n = 0
        For i = 1 To UBound(arr, 1)
            If Len(Trim$(CelluleTexte(arr(i, 3)))) > 0 Then
                s = "{""id"":" & JStr(CelluleTexte(arr(i, 14)))
                s = s & ",""date"":" & JDate(arr(i, 1))
                s = s & ",""type"":" & JStr(UCase$(CelluleTexte(arr(i, 2))))
                s = s & ",""ref"":" & JStr(Trim$(CelluleTexte(arr(i, 3))))
                s = s & ",""designation"":" & JStr(CelluleTexte(arr(i, 4)))
                s = s & ",""qte"":" & JNum(arr(i, 5), "null")
                s = s & ",""delta"":" & JNum(arr(i, 6), "null")
                s = s & ",""stockAvant"":" & JNum(arr(i, 7), "null")
                s = s & ",""stockApres"":" & JNum(arr(i, 8), "null")
                s = s & ",""lot"":" & JStr(CelluleTexte(arr(i, 9)))
                s = s & ",""serie"":" & JStr(CelluleTexte(arr(i, 10)))
                s = s & ",""cartonOuvert"":" & JBool(arr(i, 11))
                s = s & ",""code"":" & JStr(CelluleTexte(arr(i, 12)))
                s = s & ",""source"":" & JStr(CelluleTexte(arr(i, 13)))
                s = s & "}"
                n = n + 1
                parts(n) = s
            End If
        Next i
        If n > 0 Then
            ReDim Preserve parts(1 To n)
            sMvt = Join(parts, "," & vbLf)
        End If
    End If

    s = "{" & vbLf
    s = s & """app"":""StockScan""," & vbLf
    s = s & """version"":1," & vbLf
    s = s & """source"":""Excel""," & vbLf
    s = s & """exportDate"":" & JStr(Format$(Now, "yyyy-mm-dd\Thh:mm:ss")) & "," & vbLf
    s = s & """articles"":[" & vbLf & sArt & vbLf & "]," & vbLf
    s = s & """mouvements"":[" & vbLf & sMvt & vbLf & "]" & vbLf
    s = s & "}" & vbLf
    ConstruireJSON = s
End Function

Private Function JStr(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    s = Replace(s, ChrW$(&H241D), "\u001d")
    JStr = """" & s & """"
End Function

Private Function JNum(ByVal v As Variant, ByVal siVide As String) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        JNum = siVide
    ElseIf VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then
            JNum = siVide
        ElseIf IsNumeric(v) Then
            JNum = Replace(CStr(CDbl(v)), ",", ".")
        Else
            JNum = siVide
        End If
    ElseIf VarType(v) = vbBoolean Then
        JNum = siVide
    ElseIf IsNumeric(v) Then
        JNum = Replace(CStr(CDbl(v)), ",", ".")
    Else
        JNum = siVide
    End If
End Function

Private Function JBool(ByVal v As Variant) As String
    Dim s As String
    s = UCase$(Trim$(CelluleTexte(v)))
    If s = "OUI" Or s = "VRAI" Or s = "TRUE" Or s = "X" Or s = "1" Then
        JBool = "true"
    Else
        JBool = "false"
    End If
End Function

Private Function JDate(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        JDate = "null"
    ElseIf VarType(v) = vbDate Then
        JDate = JStr(Format$(v, "yyyy-mm-dd\Thh:mm:ss"))
    ElseIf VarType(v) = vbDouble Then
        JDate = JStr(Format$(CDate(v), "yyyy-mm-dd\Thh:mm:ss"))
    ElseIf Len(Trim$(CStr(v))) = 0 Then
        JDate = "null"
    Else
        JDate = JStr(Trim$(CStr(v)))
    End If
End Function

Private Function JListe(ByVal s As String) As String
    Dim t As Variant, i As Long, r As String, x As String
    If Len(Trim$(s)) = 0 Then
        JListe = "[]"
        Exit Function
    End If
    t = Split(s, "|")
    For i = LBound(t) To UBound(t)
        x = Trim$(CStr(t(i)))
        If Len(x) > 0 Then
            If Len(r) > 0 Then r = r & ","
            r = r & JStr(x)
        End If
    Next i
    JListe = "[" & r & "]"
End Function

' =====================================================================
'  LECTEUR JSON (objets -> Scripting.Dictionary, tableaux -> Collection)
' =====================================================================

Public Function JsonParse(ByVal txt As String) As Object
    Dim v As Variant
    If Len(txt) > 0 Then
        If Left$(txt, 1) = ChrW$(&HFEFF) Then txt = Mid$(txt, 2)
    End If
    pTxt = txt
    pPos = 1
    pLen = Len(txt)
    pBs = -1
    SauterBlancs
    If pPos > pLen Then
        Set JsonParse = Nothing
        Exit Function
    End If
    LireValeur v
    If IsObject(v) Then
        Set JsonParse = v
    Else
        Set JsonParse = Nothing
    End If
    pTxt = ""
End Function

Private Sub LireValeur(ByRef v As Variant)
    Dim c As String
    SauterBlancs
    If pPos > pLen Then Err.Raise vbObjectError + 513, , "JSON incomplet."
    c = Mid$(pTxt, pPos, 1)
    Select Case c
        Case "{"
            Set v = LireObjet()
        Case "["
            Set v = LireTableau()
        Case """"
            v = LireChaine()
        Case "t"
            v = True
            pPos = pPos + 4
        Case "f"
            v = False
            pPos = pPos + 5
        Case "n"
            v = Null
            pPos = pPos + 4
        Case Else
            v = LireNombre()
    End Select
End Sub

Private Function LireObjet() As Object
    Dim d As Object, k As String, c As String
    Set d = CreateObject("Scripting.Dictionary")
    pPos = pPos + 1
    SauterBlancs
    If Mid$(pTxt, pPos, 1) = "}" Then
        pPos = pPos + 1
    Else
        Do
            SauterBlancs
            If Mid$(pTxt, pPos, 1) <> """" Then Err.Raise vbObjectError + 514, , "JSON invalide : clé attendue (position " & pPos & ")."
            k = LireChaine()
            SauterBlancs
            If Mid$(pTxt, pPos, 1) <> ":" Then Err.Raise vbObjectError + 515, , "JSON invalide : « : » attendu (position " & pPos & ")."
            pPos = pPos + 1
            AjouterDansDict d, k
            SauterBlancs
            c = Mid$(pTxt, pPos, 1)
            pPos = pPos + 1
            If c = "}" Then Exit Do
            If c <> "," Then Err.Raise vbObjectError + 516, , "JSON invalide : « , » ou « } » attendu (position " & (pPos - 1) & ")."
        Loop
    End If
    Set LireObjet = d
End Function

Private Sub AjouterDansDict(ByVal d As Object, ByVal k As String)
    Dim v As Variant
    LireValeur v
    If d.Exists(k) Then d.Remove k
    d.Add k, v
End Sub

Private Function LireTableau() As Collection
    Dim col As Collection, c As String
    Set col = New Collection
    pPos = pPos + 1
    SauterBlancs
    If Mid$(pTxt, pPos, 1) = "]" Then
        pPos = pPos + 1
    Else
        Do
            AjouterDansListe col
            SauterBlancs
            c = Mid$(pTxt, pPos, 1)
            pPos = pPos + 1
            If c = "]" Then Exit Do
            If c <> "," Then Err.Raise vbObjectError + 517, , "JSON invalide : « , » ou « ] » attendu (position " & (pPos - 1) & ")."
        Loop
    End If
    Set LireTableau = col
End Function

Private Sub AjouterDansListe(ByVal col As Collection)
    Dim v As Variant
    LireValeur v
    col.Add v
End Sub

Private Function ProchainAntislash() As Long
    If pBs = -1 Then
        pBs = InStr(pPos, pTxt, "\")
    ElseIf pBs > 0 And pBs < pPos Then
        pBs = InStr(pPos, pTxt, "\")
    End If
    ProchainAntislash = pBs
End Function

Private Function LireChaine() As String
    Dim s As String, q As Long, b As Long, c As String, avance As Long
    pPos = pPos + 1
    Do
        q = InStr(pPos, pTxt, """")
        If q = 0 Then Err.Raise vbObjectError + 518, , "JSON invalide : chaîne non terminée."
        b = ProchainAntislash()
        If b > 0 And b < q Then
            s = s & Mid$(pTxt, pPos, b - pPos)
            c = Mid$(pTxt, b + 1, 1)
            avance = 2
            Select Case c
                Case "n": s = s & vbLf
                Case "r": s = s & vbCr
                Case "t": s = s & vbTab
                Case "b": s = s & Chr$(8)
                Case "f": s = s & Chr$(12)
                Case "u"
                    s = s & ChrW$(CLng("&H" & Mid$(pTxt, b + 2, 4)))
                    avance = 6
                Case Else
                    s = s & c
            End Select
            pPos = b + avance
        Else
            s = s & Mid$(pTxt, pPos, q - pPos)
            pPos = q + 1
            Exit Do
        End If
    Loop
    LireChaine = s
End Function

Private Function LireNombre() As Variant
    Dim debut As Long, c As String
    debut = pPos
    Do While pPos <= pLen
        c = Mid$(pTxt, pPos, 1)
        If InStr(1, "+-0123456789.eE", c) = 0 Then Exit Do
        pPos = pPos + 1
    Loop
    If pPos = debut Then Err.Raise vbObjectError + 519, , "JSON invalide : caractère inattendu « " & Mid$(pTxt, pPos, 1) & " » (position " & pPos & ")."
    LireNombre = Val(Mid$(pTxt, debut, pPos - debut))
End Function

Private Sub SauterBlancs()
    Dim c As String
    Do While pPos <= pLen
        c = Mid$(pTxt, pPos, 1)
        If c = " " Or c = vbTab Or c = vbCr Or c = vbLf Then
            pPos = pPos + 1
        Else
            Exit Do
        End If
    Loop
End Sub

' =====================================================================
'  OUTILS
' =====================================================================

Private Function Feuille(ByVal nom As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nom)
    On Error GoTo 0
    If ws Is Nothing Then Err.Raise vbObjectError + 700, , "Feuille « " & nom & " » introuvable (ne renomme pas les onglets Stock, Mouvements et Inventaire)."
    Set Feuille = ws
End Function

Private Function ObtenirListe(ByVal o As Object, ByVal cle As String) As Collection
    Dim c As Collection
    If o.Exists(cle) Then
        If TypeName(o.Item(cle)) = "Collection" Then Set c = o.Item(cle)
    End If
    If c Is Nothing Then Set c = New Collection
    Set ObtenirListe = c
End Function

Private Function Champ(ByVal o As Object, ByVal cle As String) As Variant
    Champ = Empty
    If o Is Nothing Then Exit Function
    If Not o.Exists(cle) Then Exit Function
    If IsObject(o.Item(cle)) Then
        Champ = JoindreListe(o.Item(cle))
    ElseIf IsNull(o.Item(cle)) Then
        Champ = Empty
    Else
        Champ = o.Item(cle)
    End If
End Function

Private Function JoindreListe(ByVal v As Variant) As String
    Dim x As Variant, s As String
    If TypeName(v) = "Collection" Then
        For Each x In v
            If Not IsObject(x) Then
                If Not IsNull(x) Then
                    If Len(s) > 0 Then s = s & " | "
                    s = s & CStr(x)
                End If
            End If
        Next x
    End If
    JoindreListe = s
End Function

Private Function Texte(ByVal v As Variant) As String
    If IsObject(v) Then
        Texte = ""
    ElseIf IsEmpty(v) Or IsNull(v) Or IsError(v) Then
        Texte = ""
    ElseIf VarType(v) = vbBoolean Then
        Texte = IIf(v, "OUI", "NON")
    Else
        Texte = Replace(CStr(v), ChrW$(29), ChrW$(&H241D))
    End If
End Function

Private Function CelluleTexte(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        CelluleTexte = ""
    Else
        CelluleTexte = CStr(v)
    End If
End Function

Private Function Nombre(ByVal v As Variant, ByVal defaut As Variant) As Variant
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then
        Nombre = defaut
    ElseIf VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then
            Nombre = defaut
        Else
            Nombre = Val(Replace(Trim$(v), ",", "."))
        End If
    ElseIf VarType(v) = vbBoolean Then
        Nombre = defaut
    ElseIf IsNumeric(v) Then
        Nombre = CDbl(v)
    Else
        Nombre = defaut
    End If
End Function

Private Function NombreCellule(ByVal v As Variant) As Double
    If EstNombre(v) Then
        NombreCellule = CDbl(v)
    Else
        NombreCellule = 0
    End If
End Function

Private Function EstNombre(ByVal v As Variant) As Boolean
    EstNombre = False
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Then Exit Function
    If VarType(v) = vbString Then
        If Len(Trim$(v)) = 0 Then Exit Function
    End If
    EstNombre = IsNumeric(v)
End Function

Private Function OuiNon(ByVal v As Variant, ByVal siFaux As String) As String
    Dim s As String
    OuiNon = siFaux
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        If v Then OuiNon = "OUI"
        Exit Function
    End If
    s = UCase$(Trim$(CStr(v)))
    If s = "OUI" Or s = "TRUE" Or s = "VRAI" Or s = "1" Or s = "X" Then OuiNon = "OUI"
End Function

Private Function DateIso(ByVal v As Variant) As Variant
    Dim s As String, d As Date
    DateIso = Empty
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then
        DateIso = v
        Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    DateIso = s
    If Len(s) < 10 Then Exit Function
    If Mid$(s, 5, 1) <> "-" Or Mid$(s, 8, 1) <> "-" Then Exit Function
    On Error GoTo Fin
    d = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
    If Len(s) >= 16 Then
        If Len(s) >= 19 Then
            d = d + TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), CInt(Mid$(s, 18, 2)))
        Else
            d = d + TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), 0)
        End If
    End If
    DateIso = d
Fin:
End Function

Private Function DerniereLigne(ByVal ws As Worksheet, ByVal col As Long) As Long
    DerniereLigne = ws.Cells(ws.Rows.Count, col).End(XL_UP).Row
End Function

Private Function DerniereLigneMvt(ByVal ws As Worksheet) As Long
    Dim a As Long, b As Long, c As Long
    a = DerniereLigne(ws, 1)
    b = DerniereLigne(ws, 3)
    c = DerniereLigne(ws, 14)
    If b > a Then a = b
    If c > a Then a = c
    DerniereLigneMvt = a
End Function

Private Function LireBloc(ByVal ws As Worksheet, ByVal der As Long, ByVal nbCol As Long) As Variant
    LireBloc = ws.Range(ws.Cells(2, 1), ws.Cells(der, nbCol)).Value
End Function

Private Sub ViderDonnees(ByVal ws As Worksheet, ByVal nbCol As Long)
    Dim der As Long
    With ws.UsedRange
        der = .Row + .Rows.Count - 1
    End With
    If der >= 2 Then ws.Range(ws.Cells(2, 1), ws.Cells(der, nbCol)).ClearContents
End Sub

Private Sub FormaterTexte(ByVal ws As Worksheet, ByVal colonnes As Variant)
    Dim i As Long
    For i = LBound(colonnes) To UBound(colonnes)
        ws.Columns(colonnes(i)).NumberFormat = "@"
    Next i
End Sub

Private Function IndexColonne(ByVal ws As Worksheet, ByVal col As Long, ByVal der As Long) As Object
    Dim d As Object, arr As Variant, i As Long, k As String
    Set d = CreateObject("Scripting.Dictionary")
    If der >= 2 Then
        arr = ws.Range(ws.Cells(2, col), ws.Cells(der + 1, col)).Value
        For i = 1 To UBound(arr, 1) - 1
            k = Trim$(CelluleTexte(arr(i, 1)))
            If Len(k) > 0 Then
                If Not d.Exists(k) Then d.Add k, i + 1
            End If
        Next i
    End If
    Set IndexColonne = d
End Function

Private Function IndexDesignations() As Object
    Dim d As Object, ws As Worksheet, der As Long, arr As Variant, i As Long, k As String
    Set d = CreateObject("Scripting.Dictionary")
    Set ws = Feuille(NOM_STOCK)
    der = DerniereLigne(ws, 1)
    If der >= 2 Then
        arr = ws.Range(ws.Cells(2, 1), ws.Cells(der, 2)).Value
        For i = 1 To UBound(arr, 1)
            k = Trim$(CelluleTexte(arr(i, 1)))
            If Len(k) > 0 Then
                If Not d.Exists(k) Then d.Add k, CelluleTexte(arr(i, 2))
            End If
        Next i
    End If
    Set IndexDesignations = d
End Function

Private Function LireFichierUTF8(ByVal chemin As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile chemin
    LireFichierUTF8 = st.ReadText(-1)
    st.Close
End Function

Private Sub EcrireFichierUTF8(ByVal chemin As String, ByVal contenu As String)
    Dim st As Object, bin As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText contenu
    st.Position = 3
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 1
    bin.Open
    st.CopyTo bin
    bin.SaveToFile chemin, 2
    bin.Close
    st.Close
End Sub
