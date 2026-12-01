Attribute VB_Name = "Module1"
Option Explicit

'==========================================================================
'  STOCKMANAGER - VERSION SIMPLIFIEE
'  Projet VBA - Controle de gestion
'
'  Ce module remplace l'ancien Module1. Il garde le meme moteur de calcul
'  (stock de securite, point de commande, statuts, classe ABC) mais avec
'  une interface volontairement simple : des feuilles Excel classiques,
'  des boutons standards et des messages MsgBox.
'
'  Plan du module :
'    PARTIE 1 - Constantes (noms des feuilles et des colonnes)
'    PARTIE 2 - Lancement et preparation du classeur
'    PARTIE 3 - Moteur de calcul du stock
'    PARTIE 4 - Saisie des mouvements et des produits
'    PARTIE 5 - Tableau de bord
'    PARTIE 6 - Commandes fournisseurs
'    PARTIE 7 - Navigation (macros des boutons)
'    PARTIE 8 - Petits outils
'==========================================================================


'==========================================================================
' PARTIE 1 - CONSTANTES
'==========================================================================

' Feuilles d'interface
Private Const F_ACC As String = "Accueil"
Private Const F_SAISIE As String = "Saisie"
Private Const F_DASH As String = "Tableau_de_bord"
Private Const F_CMD As String = "Commandes"

' Feuilles de donnees
Private Const F_PROD As String = "Produits"
Private Const F_MOUV As String = "Mouvements"
Private Const F_GAM As String = "Gammes"
Private Const F_LIG As String = "Lignes"
Private Const F_CMDE As String = "Cmd_Entetes"
Private Const F_CMDL As String = "Cmd_Lignes"
Private Const F_PARAM As String = "Parametres"
Private Const F_LISTES As String = "Listes"

' Colonnes de la feuille Produits (A a K saisies, H a S calculees)
Private Const C_CODE As Long = 1
Private Const C_NOM As Long = 2
Private Const C_GAMME As Long = 3
Private Const C_LIGNE As Long = 4
Private Const C_PRIX As Long = 5
Private Const C_INIT As Long = 6
Private Const C_SEUIL As Long = 7
Private Const C_STOCK As Long = 8
Private Const C_VALEUR As Long = 9
Private Const C_STATUT As Long = 10
Private Const C_DELAI As Long = 11
Private Const C_CONSO As Long = 12
Private Const C_ECART As Long = 13
Private Const C_SS As Long = 14
Private Const C_PC As Long = 15
Private Const C_COUV As Long = 16
Private Const C_QTE As Long = 17
Private Const C_ABC As Long = 18
Private Const C_ENCDE As Long = 19
Private Const NB_COL As Long = 19

' Colonnes de la feuille Mouvements
Private Const M_DATE As Long = 1
Private Const M_CODE As Long = 2
Private Const M_TYPE As Long = 4
Private Const M_QTE As Long = 5

' Lignes de la feuille Parametres (valeur en colonne B)
Private Const P_TAUX As Long = 3
Private Const P_DELAI As Long = 4
Private Const P_PERIODE As Long = 5
Private Const P_CYCLE As Long = 6
Private Const P_SURSTOCK As Long = 7
Private Const P_LIMA As Long = 8
Private Const P_LIMB As Long = 9
Private Const P_TVA As Long = 10
Private Const P_NJ As Long = 12
Private Const P_DATECALC As Long = 13
Private Const P_USER As Long = 16

' Statuts des produits et types de mouvements
Private Const S_RUPTURE As String = "RUPTURE"
Private Const S_CRITIQUE As String = "CRITIQUE"
Private Const S_COMMANDER As String = "A COMMANDER"
Private Const S_NORMAL As String = "NORMAL"
Private Const S_SURSTOCK As String = "SURSTOCK"
Private Const S_DORMANT As String = "DORMANT"
Private Const T_ENTREE As String = "ENTREE"
Private Const T_SORTIE As String = "SORTIE"
Private Const T_INVENT As String = "INVENTAIRE"
Private Const CMD_ATTENTE As String = "EN ATTENTE"
Private Const CMD_RECUE As String = "RECUE"


'==========================================================================
' PARTIE 2 - LANCEMENT ET PREPARATION DU CLASSEUR
'==========================================================================

' Macro principale (bouton "Lancer StockManager" de l'accueil)
Public Sub LancerStockManager()
    Dim nom As String
    On Error GoTo Erreur

    ' 1. Nom de l'utilisateur, enregistre dans chaque mouvement
    nom = InputBox("Votre prénom (il sera enregistré dans les mouvements) :", _
                   "StockManager", NomUtilisateur())
    If Trim(nom) <> "" Then
        FeuilleOuCree(F_PARAM).Range("A16").Value = "Nom de l'utilisateur"
        FeuilleOuCree(F_PARAM).Range("B16").Value = Trim(nom)
    End If

    ' 2. Preparation des feuilles, calcul, puis construction des pages
    Application.ScreenUpdating = False
    PreparerClasseur
    CalculerStock
    CreerSaisie
    MajTableauDeBord
    MajCommandes
    CreerAccueil
    OrdonnerFeuilles
    Application.ScreenUpdating = True

    Ouvrir F_ACC
    MsgBox "StockManager est prêt. Les stocks sont à jour.", vbInformation, "StockManager"
    Exit Sub

Erreur:
    Application.ScreenUpdating = True
    MsgBox "Erreur au lancement : " & Err.Description, vbCritical, "StockManager"
End Sub

' Cree les feuilles manquantes, les en-tetes, les parametres et les listes
Private Sub PreparerClasseur()
    Dim wpar As Worksheet, wp As Worksheet, wl As Worksheet, w As Worksheet
    Dim anciennes As Variant, k As Long, i As Long

    ' 1. Supprimer les pages de l'ancienne version (si elles existent)
    anciennes = Array("Stock", "Fiche_Produit", "Journal", "Reglages", "Bon_Commande", _
                      "Dashboard", "Dashboard_Pro", "Historique_Commandes")
    Application.DisplayAlerts = False
    For k = 0 To UBound(anciennes)
        If FeuilleExiste(CStr(anciennes(k))) Then ThisWorkbook.Worksheets(CStr(anciennes(k))).Delete
    Next k
    Application.DisplayAlerts = True

    ' 2. Parametres par defaut (seulement si la feuille est vide)
    Set wpar = FeuilleOuCree(F_PARAM)
    If Txt(wpar.Range("A3").Value) = "" Then
        wpar.Range("A3:B3").Value = Array("Taux de service visé", 0.95)
        wpar.Range("A4:B4").Value = Array("Délai d'appro par défaut (jours)", 7)
        wpar.Range("A5:B5").Value = Array("Période d'analyse (jours, 0 = auto)", 0)
        wpar.Range("A6:B6").Value = Array("Cycle de commande (jours)", 14)
        wpar.Range("A7:B7").Value = Array("Seuil de surstock (jours de couverture)", 60)
        wpar.Range("A8:B8").Value = Array("Limite classe A", 0.8)
        wpar.Range("A9:B9").Value = Array("Limite classe B", 0.95)
        wpar.Range("A10:B10").Value = Array("Taux de TVA", 0.2)
        wpar.Range("A12").Value = "Période analysée (jours)"
        wpar.Range("A13").Value = "Dernier calcul"
    End If
    wpar.Range("A1").Value = "PARAMÈTRES (modifiables directement dans la colonne B)"
    wpar.Range("A15:B15").ClearContents      ' ancien "mode application", inutile ici
    wpar.Columns("A").ColumnWidth = 42
    wpar.Visible = xlSheetVisible

    ' 3. En-tetes des colonnes calculees de Produits
    Set wp = ThisWorkbook.Worksheets(F_PROD)
    wp.Range(wp.Cells(1, C_STOCK), wp.Cells(1, NB_COL)).Value = Array("Stock_Actuel", "Valeur_Stock", _
        "Statut", "Delai_Appro_j", "Conso_Moy_Jour", "Ecart_Type_Jour", "Stock_Securite", _
        "Point_Commande", "Couverture_j", "Qte_A_Commander", "Classe_ABC", "En_Commande")
    For i = 2 To DerniereLigne(wp, C_CODE)
        If Txt(wp.Cells(i, C_CODE).Value) <> "" And Txt(wp.Cells(i, C_DELAI).Value) = "" Then
            wp.Cells(i, C_DELAI).Value = Param(P_DELAI, 7)
        End If
    Next i

    ' 4. En-tetes des autres tables
    FeuilleOuCree(F_MOUV).Range("A1:I1").Value = Array("Date_Heure", "Code_Produit", "Nom_Produit", _
        "Type_Mouvement", "Quantite", "Stock_Avant", "Stock_Apres", "Utilisateur", "Commentaire")
    FeuilleOuCree(F_CMDE).Range("A1:H1").Value = Array("Num_Commande", "Date", "Nb_Lignes", _
        "Montant_HT", "Montant_TTC", "Statut", "Date_Reception", "Etabli_Par")
    FeuilleOuCree(F_CMDL).Range("A1:F1").Value = Array("Num_Commande", "Code_Produit", _
        "Designation", "Quantite", "Prix_Unitaire", "Montant_HT")

    ' 5. Listes deroulantes (feuille cachee + noms definis)
    Set wl = FeuilleOuCree(F_LISTES)
    wl.Cells.ClearContents
    wl.Range("A1:A4").Value = Application.WorksheetFunction.Transpose(Array("Types", T_ENTREE, T_SORTIE, T_INVENT))
    wl.Visible = xlSheetHidden
    DefinirNom "L_Produits", "=OFFSET(" & F_PROD & "!$A$2,0,0,MAX(1,COUNTA(" & F_PROD & "!$A:$A)-1),1)"
    DefinirNom "L_Lignes", "=OFFSET(" & F_LIG & "!$A$2,0,0,MAX(1,COUNTA(" & F_LIG & "!$A:$A)-1),1)"
    DefinirNom "L_Types", "=" & F_LISTES & "!$A$2:$A$4"

    ' 6. Mise en forme simple des tables de donnees
    For Each w In ThisWorkbook.Worksheets
        Select Case w.Name
            Case F_PROD, F_MOUV, F_GAM, F_LIG, F_CMDE, F_CMDL
                With w.Range("A1", w.Cells(1, w.Cells(1, w.Columns.Count).End(xlToLeft).Column))
                    .Font.Bold = True
                    .Font.Color = vbWhite
                    .Interior.Color = RGB(30, 41, 59)
                End With
                w.Columns.AutoFit
        End Select
    Next w
    ThisWorkbook.Worksheets(F_MOUV).Columns(M_DATE).NumberFormat = "dd/mm/yyyy hh:mm"
    ColorerStatuts
End Sub

' Couleur automatique de la colonne Statut (mise en forme conditionnelle)
Private Sub ColorerStatuts()
    Dim wp As Worksheet, zone As Range, statuts As Variant, couleurs As Variant, k As Long

    Set wp = ThisWorkbook.Worksheets(F_PROD)
    Set zone = wp.Range(wp.Cells(2, C_STATUT), wp.Cells(5000, C_STATUT))
    zone.FormatConditions.Delete
    zone.Interior.ColorIndex = xlNone
    zone.Font.ColorIndex = xlAutomatic

    statuts = Array(S_RUPTURE, S_CRITIQUE, S_COMMANDER, S_NORMAL, S_SURSTOCK, S_DORMANT)
    couleurs = Array(RGB(248, 113, 113), RGB(251, 146, 60), RGB(253, 224, 71), _
                     RGB(134, 239, 172), RGB(147, 197, 253), RGB(203, 213, 225))
    For k = 0 To 5
        zone.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, _
            Formula1:="=""" & statuts(k) & """").Interior.Color = couleurs(k)
    Next k
End Sub

' Page d'accueil : un bouton par fonction
Private Sub CreerAccueil()
    Dim ws As Worksheet, menu As Variant, k As Long, r As Long

    Set ws = FeuilleOuCree(F_ACC)
    ViderFeuille ws
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 70

    ws.Range("B2").Value = "StockManager"
    ws.Range("B2").Font.Size = 20
    ws.Range("B2").Font.Bold = True
    ws.Range("B3").Value = "Gestion des stocks et calcul du stock de sécurité - Projet VBA Contrôle de gestion"
    MajInfosAccueil

    ' Texte du bouton, macro appelee, explication
    menu = Array( _
        Array("Saisir un mouvement / un produit", "AllerSaisie", "Entrées, sorties, inventaires et ajout de nouveaux produits"), _
        Array("Consulter le stock", "AllerStock", "Feuille Produits : stock, stock de sécurité, point de commande, statut"), _
        Array("Tableau de bord", "AllerTableauDeBord", "Indicateurs clés, répartition par statut, par gamme et ABC"), _
        Array("Commandes fournisseurs", "AllerCommandes", "Générer une commande et réceptionner les livraisons"), _
        Array("Journal des mouvements", "AllerJournal", "Historique complet (filtres Excel sur la feuille Mouvements)"), _
        Array("Paramètres", "AllerParametres", "Taux de service, délais, cycle de commande, limites ABC"), _
        Array("Recalculer", "Recalculer", "Relance le calcul après une modification directe des données"))

    For k = 0 To UBound(menu)
        r = 7 + k * 2
        ws.Rows(r).RowHeight = 28
        AjouterBouton ws, "B" & r, CStr(menu(k)(0)), CStr(menu(k)(1)), ws.Columns("B").Width - 6
        ws.Cells(r, 3).Value = menu(k)(2)
        ws.Cells(r, 3).VerticalAlignment = xlCenter
    Next k
End Sub

' Met a jour la ligne d'information de l'accueil
Private Sub MajInfosAccueil()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(F_ACC)
    ws.Range("B4").Value = "Utilisateur : " & NomUtilisateur() & "     |     Dernier calcul : " & _
        Format(Param(P_DATECALC, Now), "dd/mm/yyyy hh:nn")
    ws.Range("B4").Font.Italic = True
End Sub

' Page de saisie : deux formulaires simples dans des cellules
Private Sub CreerSaisie()
    Dim ws As Worksheet

    Set ws = FeuilleOuCree(F_SAISIE)
    ViderFeuille ws
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 26
    ws.Columns("C").ColumnWidth = 36
    ws.Columns("D").ColumnWidth = 3
    ws.Range("B1").Value = "SAISIE"
    ws.Range("B1").Font.Size = 16
    ws.Range("B1").Font.Bold = True
    ws.Rows(1).RowHeight = 30
    AjouterBouton ws, "E1", "Accueil", "AllerAccueil", 100

    ' --- Formulaire 1 : nouveau mouvement ---
    ws.Range("B3").Value = "NOUVEAU MOUVEMENT"
    ws.Range("B3").Font.Bold = True
    ws.Range("B4:B10").Value = Application.WorksheetFunction.Transpose(Array("Code produit", _
        "Désignation", "Stock actuel", "Statut", "Type de mouvement", "Quantité", "Commentaire"))
    ws.Range("C5").Formula = "=IFERROR(INDEX(" & F_PROD & "!$B:$B,MATCH($C$4," & F_PROD & "!$A:$A,0)),"""")"
    ws.Range("C6").Formula = "=IFERROR(INDEX(" & F_PROD & "!$H:$H,MATCH($C$4," & F_PROD & "!$A:$A,0)),"""")"
    ws.Range("C7").Formula = "=IFERROR(INDEX(" & F_PROD & "!$J:$J,MATCH($C$4," & F_PROD & "!$A:$A,0)),"""")"
    ws.Range("C5:C7").Interior.Color = RGB(241, 245, 249)
    ws.Range("C6").HorizontalAlignment = xlLeft
    ChampSaisie ws.Range("C4,C8,C9,C10")
    Liste ws.Range("C4"), "=L_Produits"
    Liste ws.Range("C8"), "=L_Types"
    ws.Range("C8").Value = T_SORTIE
    ws.Range("B11").Value = "Inventaire : saisir la quantité comptée, l'écart est calculé automatiquement."
    ws.Range("B11").Font.Italic = True
    ws.Range("B11").Font.Size = 9
    AjouterBouton ws, "E4", "Valider le mouvement", "ValiderMouvement", 150
    AjouterBouton ws, "E6", "Effacer", "EffacerMouvement", 150

    ' --- Formulaire 2 : nouveau produit ---
    ws.Range("B14").Value = "NOUVEAU PRODUIT"
    ws.Range("B14").Font.Bold = True
    ws.Range("B15:B22").Value = Application.WorksheetFunction.Transpose(Array("Code produit", _
        "Désignation", "Ligne", "Gamme (automatique)", "Prix unitaire (€)", "Stock initial", _
        "Seuil minimum", "Délai d'appro (jours)"))
    ChampSaisie ws.Range("C15,C16,C17,C19,C20,C21,C22")
    Liste ws.Range("C17"), "=L_Lignes"
    ws.Range("C18").Formula = "=IFERROR(INDEX(" & F_LIG & "!$C:$C,MATCH($C$17," & F_LIG & "!$A:$A,0)),"""")"
    ws.Range("C18").Interior.Color = RGB(241, 245, 249)
    ws.Range("C15").Value = ProchainCode(F_PROD, "PROD-", 3)
    ws.Range("C22").Value = Param(P_DELAI, 7)
    ws.Range("B24").Value = "Pour créer une gamme ou une ligne, ajoutez une ligne directement dans les feuilles Gammes et Lignes."
    ws.Range("B24").Font.Italic = True
    ws.Range("B24").Font.Size = 9
    AjouterBouton ws, "E15", "Ajouter le produit", "AjouterProduit", 150
End Sub

' Range les onglets dans un ordre logique
Private Sub OrdonnerFeuilles()
    Dim ordre As Variant, k As Long
    ordre = Array(F_ACC, F_SAISIE, F_DASH, F_CMD, F_PROD, F_MOUV, F_GAM, F_LIG, F_CMDE, F_CMDL, F_PARAM)
    If ThisWorkbook.Worksheets(1).Name <> F_ACC Then ThisWorkbook.Worksheets(F_ACC).Move Before:=ThisWorkbook.Worksheets(1)
    For k = 1 To UBound(ordre)
        ThisWorkbook.Worksheets(CStr(ordre(k))).Move After:=ThisWorkbook.Worksheets(CStr(ordre(k - 1)))
    Next k
End Sub


'==========================================================================
' PARTIE 3 - MOTEUR DE CALCUL DU STOCK
'
'  Pour chaque produit :
'    Stock actuel        = stock initial + entrees - sorties + ecarts d'inventaire
'    Conso moyenne (mu)  = total des sorties / nombre de jours analyses
'    Ecart-type (sigma)  = ecart-type des sorties journalieres
'    Stock de securite   = z x sigma x racine(delai)   (au minimum le seuil saisi)
'                          z = loi normale inverse du taux de service (95 % -> 1,645)
'    Point de commande   = mu x delai + stock de securite
'    Couverture (jours)  = stock actuel / mu
'    Qte a commander     = (point de commande + mu x cycle) - stock - deja en commande
'    Classe ABC          = A jusqu'a 80 % de la valeur cumulee, B jusqu'a 95 %, sinon C
'==========================================================================

Private Sub CalculerStock()
    Dim wp As Worksheet, wm As Worksheet, wpar As Worksheet, we As Worksheet, wlg As Worksheet
    Dim produits As Variant, mv As Variant, res() As Variant
    Dim posProduit As New Collection, cmdAttente As New Collection
    Dim conso() As Double, variation() As Double, enCommande() As Double, valeur() As Double
    Dim derP As Long, derM As Long, nP As Long, nJ As Long, i As Long, j As Long, p As Long
    Dim dMin As Double, dMax As Double, dDebut As Double, d As Double, q As Double
    Dim typ As String, aDesMouvements As Boolean
    Dim taux As Double, z As Double, cycleCde As Double, jSurstock As Double, limA As Double, limB As Double
    Dim stock As Double, delai As Double, somme As Double, mu As Double, sigma As Double
    Dim ss As Double, pc As Double, couv As Double, qte As Double, statut As String
    Dim total As Double, cumul As Double

    Application.ScreenUpdating = False
    Set wp = ThisWorkbook.Worksheets(F_PROD)
    Set wm = ThisWorkbook.Worksheets(F_MOUV)
    Set wpar = ThisWorkbook.Worksheets(F_PARAM)

    ' --- 1. Lecture des produits en memoire (tableau) ---
    derP = DerniereLigne(wp, C_CODE)
    If derP < 2 Then Exit Sub
    nP = derP - 1
    produits = wp.Range(wp.Cells(2, 1), wp.Cells(derP, NB_COL)).Value
    For i = 1 To nP
        ' posProduit("PROD-001") renvoie le numero de ligne du produit dans le tableau
        If Txt(produits(i, C_CODE)) <> "" And Position(posProduit, Cle(produits(i, C_CODE))) = 0 Then
            posProduit.Add i, Cle(produits(i, C_CODE))
        End If
    Next i

    ' --- 2. Periode analysee : du premier au dernier mouvement ---
    derM = DerniereLigne(wm, M_DATE)
    If derM >= 2 Then
        mv = wm.Range(wm.Cells(2, 1), wm.Cells(derM, M_QTE)).Value
        For i = 1 To UBound(mv, 1)
            If IsDate(mv(i, M_DATE)) Then
                d = Int(CDbl(CDate(mv(i, M_DATE))))
                If Not aDesMouvements Then dMin = d: dMax = d: aDesMouvements = True
                If d < dMin Then dMin = d
                If d > dMax Then dMax = d
            End If
        Next i
    End If
    If Not aDesMouvements Then dMax = Int(CDbl(Date)): dMin = dMax
    nJ = CLng(Param(P_PERIODE, 0))
    If nJ <= 0 Then nJ = CLng(dMax - dMin) + 1
    dDebut = dMax - nJ + 1

    ' --- 3. Cumul des mouvements par produit et des sorties par jour ---
    ReDim conso(1 To nP, 1 To nJ)
    ReDim variation(1 To nP)
    ReDim enCommande(1 To nP)
    If aDesMouvements Then
        For i = 1 To UBound(mv, 1)
            p = Position(posProduit, Cle(mv(i, M_CODE)))
            If p > 0 Then
                typ = Left(Cle(mv(i, M_TYPE)), 4)      ' "ENTR", "SORT" ou "INVE"
                q = NumVal(mv(i, M_QTE))
                If typ = "ENTR" Or typ = "INVE" Then
                    variation(p) = variation(p) + q     ' pour un inventaire, q = ecart constate
                ElseIf typ = "SORT" Then
                    variation(p) = variation(p) - q
                    If IsDate(mv(i, M_DATE)) Then
                        j = CLng(Int(CDbl(CDate(mv(i, M_DATE)))) - dDebut) + 1
                        If j >= 1 And j <= nJ Then conso(p, j) = conso(p, j) + q
                    End If
                End If
            End If
        Next i
    End If

    ' --- 4. Quantites deja commandees (commandes EN ATTENTE) ---
    Set we = ThisWorkbook.Worksheets(F_CMDE)
    Set wlg = ThisWorkbook.Worksheets(F_CMDL)
    For i = 2 To DerniereLigne(we, 1)
        If Cle(we.Cells(i, 6).Value) = CMD_ATTENTE And Position(cmdAttente, Cle(we.Cells(i, 1).Value)) = 0 Then
            cmdAttente.Add 1, Cle(we.Cells(i, 1).Value)
        End If
    Next i
    For i = 2 To DerniereLigne(wlg, 1)
        If Position(cmdAttente, Cle(wlg.Cells(i, 1).Value)) > 0 Then
            p = Position(posProduit, Cle(wlg.Cells(i, 2).Value))
            If p > 0 Then enCommande(p) = enCommande(p) + NumVal(wlg.Cells(i, 4).Value)
        End If
    Next i

    ' --- 5. Parametres de gestion ---
    taux = Param(P_TAUX, 0.95)
    If taux < 0.5 Then taux = 0.5
    If taux > 0.999 Then taux = 0.999
    z = Application.WorksheetFunction.Norm_S_Inv(taux)
    cycleCde = Param(P_CYCLE, 14)
    jSurstock = Param(P_SURSTOCK, 60)
    limA = Param(P_LIMA, 0.8)
    limB = Param(P_LIMB, 0.95)

    ' --- 6. Calcul produit par produit ---
    ReDim res(1 To nP, 1 To NB_COL - C_STOCK + 1)
    ReDim valeur(1 To nP)
    For i = 1 To nP
        If Txt(produits(i, C_CODE)) <> "" Then
            stock = NumVal(produits(i, C_INIT)) + variation(i)
            delai = NumVal(produits(i, C_DELAI))
            If delai <= 0 Then delai = Param(P_DELAI, 7)

            ' Moyenne et ecart-type des sorties journalieres
            somme = 0
            For j = 1 To nJ
                somme = somme + conso(i, j)
            Next j
            mu = somme / nJ
            sigma = 0
            If nJ > 1 Then
                For j = 1 To nJ
                    sigma = sigma + (conso(i, j) - mu) ^ 2
                Next j
                sigma = Sqr(sigma / (nJ - 1))
            End If

            ' Stock de securite, point de commande, couverture
            ss = ArrondiSup(z * sigma * Sqr(delai))
            If ss < NumVal(produits(i, C_SEUIL)) Then ss = NumVal(produits(i, C_SEUIL))
            pc = ArrondiSup(mu * delai + ss)
            If mu > 0 Then couv = stock / mu Else couv = -1

            ' Statut (du plus urgent au moins urgent)
            If stock <= 0 Then
                statut = S_RUPTURE
            ElseIf stock <= ss Then
                statut = S_CRITIQUE
            ElseIf stock <= pc Then
                statut = S_COMMANDER
            ElseIf somme = 0 Then
                statut = S_DORMANT
            ElseIf couv > jSurstock Then
                statut = S_SURSTOCK
            Else
                statut = S_NORMAL
            End If

            ' Quantite a commander : remonter au point de commande + un cycle de consommation
            qte = 0
            If stock <= pc Then
                If mu > 0 Then
                    qte = ArrondiSup(pc + mu * cycleCde - stock - enCommande(i))
                Else
                    qte = ArrondiSup(2 * ss - stock - enCommande(i))
                End If
                If qte < 0 Then qte = 0
            End If

            valeur(i) = stock * NumVal(produits(i, C_PRIX))
            total = total + valeur(i)
            res(i, 1) = stock
            res(i, 2) = valeur(i)
            res(i, 3) = statut
            res(i, 4) = delai
            res(i, 5) = Round(mu, 2)
            res(i, 6) = Round(sigma, 2)
            res(i, 7) = ss
            res(i, 8) = pc
            If couv < 0 Then res(i, 9) = "-" Else res(i, 9) = Round(couv, 1)
            res(i, 10) = qte
            res(i, 12) = enCommande(i)
        End If
    Next i

    ' --- 7. Classe ABC : part de la valeur des produits plus "gros" que lui ---
    For i = 1 To nP
        If Txt(produits(i, C_CODE)) <> "" Then
            cumul = 0
            For j = 1 To nP
                If valeur(j) > valeur(i) Then cumul = cumul + valeur(j)
            Next j
            If total <= 0 Then
                res(i, 11) = "C"
            ElseIf cumul / total < limA Then
                res(i, 11) = "A"
            ElseIf cumul / total < limB Then
                res(i, 11) = "B"
            Else
                res(i, 11) = "C"
            End If
        End If
    Next i

    ' --- 8. Ecriture des resultats en une seule fois ---
    wp.Range(wp.Cells(2, C_STOCK), wp.Cells(derP, NB_COL)).Value = res
    wp.Range(wp.Cells(2, C_PRIX), wp.Cells(derP, C_PRIX)).NumberFormat = "#,##0.00 €"
    wp.Range(wp.Cells(2, C_VALEUR), wp.Cells(derP, C_VALEUR)).NumberFormat = "#,##0.00 €"
    wp.Range(wp.Cells(2, C_CONSO), wp.Cells(derP, C_ECART)).NumberFormat = "0.00"
    wpar.Cells(P_NJ, 2).Value = nJ
    wpar.Cells(P_DATECALC, 2).Value = Now
    wpar.Cells(P_DATECALC, 2).NumberFormat = "dd/mm/yyyy hh:mm"
End Sub


'==========================================================================
' PARTIE 4 - SAISIE DES MOUVEMENTS ET DES PRODUITS
'==========================================================================

Public Sub ValiderMouvement()
    Dim ws As Worksheet, wp As Worksheet, wm As Worksheet
    Dim code As String, typ As String, comm As String, v As Variant
    Dim ligne As Long, r As Long, q As Double, avant As Double, apres As Double, qEcrite As Double
    Dim statut As String

    On Error GoTo Erreur
    Set ws = ThisWorkbook.Worksheets(F_SAISIE)
    Set wp = ThisWorkbook.Worksheets(F_PROD)
    Set wm = ThisWorkbook.Worksheets(F_MOUV)
    code = Cle(ws.Range("C4").Value)
    typ = Cle(ws.Range("C8").Value)
    v = ws.Range("C9").Value
    comm = Trim(Txt(ws.Range("C10").Value))

    ' 1. Controles de saisie
    ligne = LigneDuCode(wp, code)
    If ligne = 0 Then MsgBox "Choisissez un produit existant dans la liste.", vbExclamation: Exit Sub
    If typ <> T_ENTREE And typ <> T_SORTIE And typ <> T_INVENT Then
        MsgBox "Choisissez ENTREE, SORTIE ou INVENTAIRE.", vbExclamation: Exit Sub
    End If
    If Not EstNombre(v) Then MsgBox "La quantité doit être un nombre.", vbExclamation: Exit Sub
    q = CDbl(v)
    If q <> Int(q) Or q < 0 Or (q = 0 And typ <> T_INVENT) Then
        MsgBox "La quantité doit être un nombre entier positif.", vbExclamation: Exit Sub
    End If

    ' 2. Stock actuel a jour avant le mouvement
    CalculerStock
    avant = NumVal(wp.Cells(ligne, C_STOCK).Value)

    ' 3. Nouveau stock selon le type de mouvement
    Select Case typ
        Case T_ENTREE
            apres = avant + q
            qEcrite = q
        Case T_SORTIE
            If q > avant Then
                MsgBox "Refusé : stock insuffisant (" & avant & " disponibles, " & q & " demandés).", vbExclamation
                Exit Sub
            End If
            apres = avant - q
            qEcrite = q
        Case T_INVENT
            apres = q
            qEcrite = q - avant          ' on enregistre l'ecart d'inventaire
            If comm = "" Then comm = "Inventaire : écart de " & Format(qEcrite, "+0;-0;0")
    End Select

    ' 4. Enregistrement dans le journal des mouvements
    r = DerniereLigne(wm, M_DATE) + 1
    wm.Cells(r, 1).Resize(1, 9).Value = Array(Now, Txt(wp.Cells(ligne, C_CODE).Value), _
        Txt(wp.Cells(ligne, C_NOM).Value), typ, qEcrite, avant, apres, NomUtilisateur(), comm)
    wm.Cells(r, M_DATE).NumberFormat = "dd/mm/yyyy hh:mm"

    ' 5. Recalcul et message de confirmation
    CalculerStock
    ws.Range("C9:C10").ClearContents
    statut = Txt(wp.Cells(ligne, C_STATUT).Value)
    If statut = S_RUPTURE Or statut = S_CRITIQUE Or statut = S_COMMANDER Then
        MsgBox typ & " enregistrée. Stock : " & avant & " -> " & apres & vbCrLf & _
               "Attention, statut " & statut & " : commande conseillée de " & _
               wp.Cells(ligne, C_QTE).Value & " unités.", vbExclamation, "StockManager"
    Else
        MsgBox typ & " enregistrée. Stock : " & avant & " -> " & apres & " (" & statut & ").", _
               vbInformation, "StockManager"
    End If
    Exit Sub

Erreur:
    MsgBox "Erreur : " & Err.Description, vbCritical, "StockManager"
End Sub

Public Sub EffacerMouvement()
    With ThisWorkbook.Worksheets(F_SAISIE)
        .Range("C4,C9,C10").ClearContents
        .Range("C8").Value = T_SORTIE
    End With
End Sub

Public Sub AjouterProduit()
    Dim ws As Worksheet, wp As Worksheet, wl As Worksheet
    Dim code As String, nom As String, ligneCode As String
    Dim prix As Variant, stockI As Variant, seuil As Variant, delai As Variant
    Dim r As Long, rl As Long

    On Error GoTo Erreur
    Set ws = ThisWorkbook.Worksheets(F_SAISIE)
    Set wp = ThisWorkbook.Worksheets(F_PROD)
    Set wl = ThisWorkbook.Worksheets(F_LIG)
    code = Cle(ws.Range("C15").Value)
    nom = Trim(Txt(ws.Range("C16").Value))
    ligneCode = Cle(ws.Range("C17").Value)
    prix = ws.Range("C19").Value
    stockI = ws.Range("C20").Value
    seuil = ws.Range("C21").Value
    delai = ws.Range("C22").Value

    ' 1. Controles de saisie
    If code = "" Then MsgBox "Indiquez un code produit.", vbExclamation: Exit Sub
    If LigneDuCode(wp, code) > 0 Then MsgBox "Le code " & code & " existe déjà.", vbExclamation: Exit Sub
    If nom = "" Then MsgBox "Indiquez la désignation du produit.", vbExclamation: Exit Sub
    rl = LigneDuCode(wl, ligneCode)
    If rl = 0 Then MsgBox "Choisissez une ligne existante.", vbExclamation: Exit Sub
    If Not EstNombre(prix) Then MsgBox "Le prix doit être un nombre.", vbExclamation: Exit Sub
    If CDbl(prix) <= 0 Then MsgBox "Le prix doit être supérieur à zéro.", vbExclamation: Exit Sub
    If Not EstNombre(stockI) Then MsgBox "Le stock initial doit être un nombre.", vbExclamation: Exit Sub
    If CDbl(stockI) < 0 Then MsgBox "Le stock initial ne peut pas être négatif.", vbExclamation: Exit Sub
    If Not EstNombre(seuil) Then seuil = 0
    If Not EstNombre(delai) Then delai = Param(P_DELAI, 7)

    ' 2. Ajout a la fin de la feuille Produits (la gamme vient de la ligne choisie)
    r = DerniereLigne(wp, C_CODE) + 1
    wp.Cells(r, 1).Resize(1, 7).Value = Array(code, nom, Txt(wl.Cells(rl, 3).Value), ligneCode, _
        CDbl(prix), CLng(stockI), CDbl(seuil))
    wp.Cells(r, C_DELAI).Value = CDbl(delai)

    ' 3. Recalcul et remise a zero du formulaire
    CalculerStock
    ws.Range("C16,C17,C19,C20,C21").ClearContents
    ws.Range("C15").Value = ProchainCode(F_PROD, "PROD-", 3)
    ws.Range("C22").Value = Param(P_DELAI, 7)
    MsgBox "Produit " & code & " - " & nom & " ajouté.", vbInformation, "StockManager"
    Exit Sub

Erreur:
    MsgBox "Erreur : " & Err.Description, vbCritical, "StockManager"
End Sub


'==========================================================================
' PARTIE 5 - TABLEAU DE BORD
'==========================================================================

Private Sub MajTableauDeBord()
    Dim ws As Worksheet, wg As Worksheet, we As Worksheet, produits As Variant, graph As ChartObject
    Dim nP As Long, i As Long, k As Long, r As Long, g As Long, nRef As Long
    Dim statuts As Variant, nbStatut(0 To 5) As Long, valStatut(0 To 5) As Double
    Dim classes As Variant, nbClasse(0 To 2) As Long, valClasse(0 To 2) As Double
    Dim valTot As Double, montantReappro As Double, nAttente As Long
    Dim codeG As String, nbG As Long, valG As Double

    ' 1. Comptages a partir des resultats du calcul
    nP = LireProduits(produits)
    statuts = Array(S_RUPTURE, S_CRITIQUE, S_COMMANDER, S_NORMAL, S_SURSTOCK, S_DORMANT)
    classes = Array("A", "B", "C")
    For i = 1 To nP
        If Txt(produits(i, C_CODE)) <> "" Then
            nRef = nRef + 1
            valTot = valTot + NumVal(produits(i, C_VALEUR))
            montantReappro = montantReappro + NumVal(produits(i, C_QTE)) * NumVal(produits(i, C_PRIX))
            For k = 0 To 5
                If Txt(produits(i, C_STATUT)) = statuts(k) Then
                    nbStatut(k) = nbStatut(k) + 1
                    valStatut(k) = valStatut(k) + NumVal(produits(i, C_VALEUR))
                End If
            Next k
            For k = 0 To 2
                If Txt(produits(i, C_ABC)) = classes(k) Then
                    nbClasse(k) = nbClasse(k) + 1
                    valClasse(k) = valClasse(k) + NumVal(produits(i, C_VALEUR))
                End If
            Next k
        End If
    Next i
    Set we = ThisWorkbook.Worksheets(F_CMDE)
    For i = 2 To DerniereLigne(we, 1)
        If Cle(we.Cells(i, 6).Value) = CMD_ATTENTE Then nAttente = nAttente + 1
    Next i

    ' 2. Mise en page
    Set ws = FeuilleOuCree(F_DASH)
    ViderFeuille ws
    ws.Columns("A").ColumnWidth = 44
    ws.Columns("B:C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 3
    ws.Columns("E").ColumnWidth = 12
    ws.Columns("F").ColumnWidth = 34
    ws.Columns("G:J").ColumnWidth = 15
    ws.Range("A1").Value = "TABLEAU DE BORD"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Rows(1).RowHeight = 30
    AjouterBouton ws, "F1", "Actualiser", "AllerTableauDeBord", 100
    AjouterBouton ws, "G1", "Accueil", "AllerAccueil", 100

    ' Bloc 1 : indicateurs cles
    Entete ws.Range("A3:B3"), Array("Indicateur", "Valeur")
    ws.Range("A4:B4").Value = Array("Nombre de références", nRef)
    ws.Range("A5:B5").Value = Array("Valeur totale du stock", valTot)
    ws.Range("A6:B6").Value = Array("Produits à traiter (rupture, critique, à commander)", _
                                    nbStatut(0) + nbStatut(1) + nbStatut(2))
    ws.Range("A7:B7").Value = Array("Montant HT conseillé de réapprovisionnement", montantReappro)
    ws.Range("A8:B8").Value = Array("Commandes en attente de réception", nAttente)
    ws.Range("A9:B9").Value = Array("Période analysée (jours)", Param(P_NJ, ""))
    ws.Range("A10:B10").Value = Array("Dernier calcul", Param(P_DATECALC, ""))
    ws.Range("B5,B7").NumberFormat = "#,##0 €"
    ws.Range("B10").NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Range("B4:B10").HorizontalAlignment = xlRight

    ' Bloc 2 : repartition par statut (sert aussi au graphique)
    Entete ws.Range("A12:C12"), Array("Statut", "Nb produits", "Valeur du stock")
    For k = 0 To 5
        ws.Cells(13 + k, 1).Resize(1, 3).Value = Array(statuts(k), nbStatut(k), valStatut(k))
    Next k
    ws.Range("C13:C18").NumberFormat = "#,##0 €"

    ' Bloc 3 : repartition ABC
    Entete ws.Range("A20:C20"), Array("Classe ABC", "Nb produits", "Valeur du stock")
    For k = 0 To 2
        ws.Cells(21 + k, 1).Resize(1, 3).Value = Array("Classe " & classes(k), nbClasse(k), valClasse(k))
    Next k
    ws.Range("C21:C23").NumberFormat = "#,##0 €"

    ' Bloc 4 : valeur du stock par gamme
    Entete ws.Range("E3:H3"), Array("Gamme", "Nom", "Nb produits", "Valeur du stock")
    Set wg = ThisWorkbook.Worksheets(F_GAM)
    r = 4
    For g = 2 To DerniereLigne(wg, 1)
        codeG = Cle(wg.Cells(g, 1).Value)
        If codeG <> "" Then
            nbG = 0
            valG = 0
            For i = 1 To nP
                If Cle(produits(i, C_GAMME)) = codeG Then
                    nbG = nbG + 1
                    valG = valG + NumVal(produits(i, C_VALEUR))
                End If
            Next i
            ws.Cells(r, 5).Resize(1, 4).Value = Array(codeG, Txt(wg.Cells(g, 2).Value), nbG, valG)
            r = r + 1
        End If
    Next g
    ws.Range(ws.Cells(4, 8), ws.Cells(r, 8)).NumberFormat = "#,##0 €"

    ' Bloc 5 : liste des produits a traiter, du plus urgent au moins urgent
    r = r + 2
    Entete ws.Range(ws.Cells(r, 5), ws.Cells(r, 10)), _
        Array("Code", "Désignation", "Statut", "Stock", "Point de cde", "Qté à commander")
    For k = 0 To 2
        For i = 1 To nP
            If Txt(produits(i, C_STATUT)) = statuts(k) Then
                r = r + 1
                ws.Cells(r, 5).Resize(1, 6).Value = Array(produits(i, C_CODE), produits(i, C_NOM), _
                    produits(i, C_STATUT), produits(i, C_STOCK), produits(i, C_PC), produits(i, C_QTE))
            End If
        Next i
    Next k
    If nbStatut(0) + nbStatut(1) + nbStatut(2) = 0 Then ws.Cells(r + 1, 5).Value = "Aucun produit à traiter."

    ' Graphique : nombre de produits par statut
    Set graph = ws.ChartObjects.Add(ws.Range("A26").Left, ws.Range("A26").Top, ws.Range("A1:C1").Width, 230)
    With graph.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=ws.Range("A12:B18")
        .HasTitle = True
        .ChartTitle.Text = "Nombre de produits par statut"
        .HasLegend = False
    End With
End Sub


'==========================================================================
' PARTIE 6 - COMMANDES FOURNISSEURS
'==========================================================================

' Feuille Commandes : boutons + liste des commandes
Private Sub MajCommandes()
    Dim ws As Worksheet, we As Worksheet, der As Long

    Set ws = FeuilleOuCree(F_CMD)
    ViderFeuille ws
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B:H").ColumnWidth = 16
    ws.Range("A1").Value = "COMMANDES FOURNISSEURS"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Rows(1).RowHeight = 30
    ws.Range("A2").Value = "Une commande reprend tous les produits dont la quantité à commander est supérieure à 0. " & _
                           "Le détail des lignes est dans la feuille Cmd_Lignes."
    ws.Range("A2").Font.Italic = True
    ws.Rows(4).RowHeight = 28
    AjouterBouton ws, "A4", "Générer une commande", "GenererCommande", 170
    AjouterBouton ws, "C4", "Réceptionner une commande", "ReceptionnerCommande", 170
    AjouterBouton ws, "F4", "Accueil", "AllerAccueil", 100

    Set we = ThisWorkbook.Worksheets(F_CMDE)
    der = DerniereLigne(we, 1)
    ws.Range("A7").Resize(der, 8).Value = we.Range(we.Cells(1, 1), we.Cells(der, 8)).Value
    Entete ws.Range("A7:H7"), ws.Range("A7:H7").Value
    If der > 1 Then
        ws.Range("B8").Resize(der - 1, 1).NumberFormat = "dd/mm/yyyy hh:mm"
        ws.Range("G8").Resize(der - 1, 1).NumberFormat = "dd/mm/yyyy hh:mm"
        ws.Range("D8").Resize(der - 1, 2).NumberFormat = "#,##0.00 €"
    Else
        ws.Range("A8").Value = "Aucune commande pour l'instant."
    End If
End Sub

Public Sub GenererCommande()
    Dim wp As Worksheet, we As Worksheet, wl As Worksheet, produits As Variant
    Dim nP As Long, i As Long, r As Long, nL As Long, totalHT As Double, num As String

    On Error GoTo Erreur
    CalculerStock
    nP = LireProduits(produits)

    ' 1. Combien de lignes et quel montant ?
    For i = 1 To nP
        If NumVal(produits(i, C_QTE)) > 0 Then
            nL = nL + 1
            totalHT = totalHT + NumVal(produits(i, C_QTE)) * NumVal(produits(i, C_PRIX))
        End If
    Next i
    If nL = 0 Then
        MsgBox "Rien à commander : aucun produit sous le point de commande.", vbInformation
        Exit Sub
    End If
    If MsgBox("Générer une commande de " & nL & " ligne(s) pour " & Format(totalHT, "#,##0.00 €") & " HT ?", _
              vbYesNo + vbQuestion, "Nouvelle commande") = vbNo Then Exit Sub

    ' 2. En-tete de commande
    num = "BC-" & Format(Now, "yyyymmdd-hhnnss")
    Set we = ThisWorkbook.Worksheets(F_CMDE)
    r = DerniereLigne(we, 1) + 1
    we.Cells(r, 1).Resize(1, 8).Value = Array(num, Now, nL, totalHT, _
        totalHT * (1 + Param(P_TVA, 0.2)), CMD_ATTENTE, "", NomUtilisateur())

    ' 3. Lignes de commande
    Set wl = ThisWorkbook.Worksheets(F_CMDL)
    r = DerniereLigne(wl, 1)
    For i = 1 To nP
        If NumVal(produits(i, C_QTE)) > 0 Then
            r = r + 1
            wl.Cells(r, 1).Resize(1, 6).Value = Array(num, produits(i, C_CODE), produits(i, C_NOM), _
                produits(i, C_QTE), produits(i, C_PRIX), NumVal(produits(i, C_QTE)) * NumVal(produits(i, C_PRIX)))
        End If
    Next i

    ' 4. Les quantites passent "en commande" : recalcul puis affichage
    CalculerStock
    MajCommandes
    Ouvrir F_CMD
    MsgBox "Commande " & num & " créée (" & nL & " lignes, " & Format(totalHT, "#,##0 €") & " HT).", _
           vbInformation, "StockManager"
    Exit Sub

Erreur:
    MsgBox "Erreur : " & Err.Description, vbCritical, "StockManager"
End Sub

Public Sub ReceptionnerCommande()
    Dim we As Worksheet, wl As Worksheet, wp As Worksheet, wm As Worksheet
    Dim num As String, proposition As String, code As String
    Dim i As Long, rE As Long, lp As Long, r As Long, nL As Long, q As Double, avant As Double

    On Error GoTo Erreur
    Set we = ThisWorkbook.Worksheets(F_CMDE)

    ' 1. Choix de la commande (on propose la premiere commande en attente)
    For i = 2 To DerniereLigne(we, 1)
        If Cle(we.Cells(i, 6).Value) = CMD_ATTENTE Then proposition = Txt(we.Cells(i, 1).Value): Exit For
    Next i
    If proposition = "" Then MsgBox "Aucune commande en attente.", vbInformation: Exit Sub
    num = Cle(InputBox("Numéro de la commande à réceptionner :", "Réception", proposition))
    If num = "" Then Exit Sub
    rE = LigneDuCode(we, num)
    If rE = 0 Then MsgBox "Commande " & num & " introuvable.", vbExclamation: Exit Sub
    If Cle(we.Cells(rE, 6).Value) <> CMD_ATTENTE Then
        MsgBox "La commande " & num & " a déjà été réceptionnée.", vbInformation: Exit Sub
    End If

    ' 2. Une ENTREE de stock par ligne de la commande
    CalculerStock
    Set wl = ThisWorkbook.Worksheets(F_CMDL)
    Set wp = ThisWorkbook.Worksheets(F_PROD)
    Set wm = ThisWorkbook.Worksheets(F_MOUV)
    r = DerniereLigne(wm, M_DATE)
    For i = 2 To DerniereLigne(wl, 1)
        If Cle(wl.Cells(i, 1).Value) = num Then
            code = Cle(wl.Cells(i, 2).Value)
            lp = LigneDuCode(wp, code)
            If lp > 0 Then
                q = NumVal(wl.Cells(i, 4).Value)
                avant = NumVal(wp.Cells(lp, C_STOCK).Value)
                r = r + 1
                wm.Cells(r, 1).Resize(1, 9).Value = Array(Now, Txt(wp.Cells(lp, C_CODE).Value), _
                    Txt(wp.Cells(lp, C_NOM).Value), T_ENTREE, q, avant, avant + q, NomUtilisateur(), "Réception " & num)
                wm.Cells(r, M_DATE).NumberFormat = "dd/mm/yyyy hh:mm"
                nL = nL + 1
            End If
        End If
    Next i

    ' 3. La commande passe au statut RECUE
    we.Cells(rE, 6).Value = CMD_RECUE
    we.Cells(rE, 7).Value = Now
    CalculerStock
    MajCommandes
    Ouvrir F_CMD
    MsgBox "Commande " & num & " réceptionnée : " & nL & " entrée(s) de stock enregistrée(s).", _
           vbInformation, "StockManager"
    Exit Sub

Erreur:
    MsgBox "Erreur : " & Err.Description, vbCritical, "StockManager"
End Sub


'==========================================================================
' PARTIE 7 - NAVIGATION (macros appelees par les boutons)
'==========================================================================

Public Sub AllerAccueil()
    If Not FeuilleExiste(F_SAISIE) Then LancerStockManager: Exit Sub
    MajInfosAccueil
    Ouvrir F_ACC
End Sub

Public Sub AllerSaisie()
    If Not FeuilleExiste(F_SAISIE) Then CreerSaisie
    Ouvrir F_SAISIE
    ThisWorkbook.Worksheets(F_SAISIE).Range("C4").Select
End Sub

Public Sub AllerStock()
    Dim wp As Worksheet
    CalculerStock
    Set wp = ThisWorkbook.Worksheets(F_PROD)
    If Not wp.AutoFilterMode Then wp.Range("A1").CurrentRegion.AutoFilter
    Ouvrir F_PROD
End Sub

Public Sub AllerTableauDeBord()
    CalculerStock
    MajTableauDeBord
    Ouvrir F_DASH
End Sub

Public Sub AllerCommandes()
    CalculerStock
    MajCommandes
    Ouvrir F_CMD
End Sub

Public Sub AllerJournal()
    Dim wm As Worksheet
    Set wm = ThisWorkbook.Worksheets(F_MOUV)
    If Not wm.AutoFilterMode Then wm.Range("A1").CurrentRegion.AutoFilter
    Ouvrir F_MOUV
    ActiveWindow.ScrollRow = Application.WorksheetFunction.Max(1, DerniereLigne(wm, 1) - 20)
End Sub

Public Sub AllerParametres()
    Ouvrir F_PARAM
End Sub

Public Sub Recalculer()
    CalculerStock
    MajInfosAccueil
    MsgBox "Calcul terminé : stocks, stocks de sécurité, points de commande et statuts à jour.", _
           vbInformation, "StockManager"
End Sub


'==========================================================================
' PARTIE 8 - PETITS OUTILS
'==========================================================================

' Affiche une feuille en haut a gauche
Private Sub Ouvrir(ByVal nom As String)
    ThisWorkbook.Worksheets(nom).Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
End Sub

' Efface entierement une feuille d'interface (contenu, formats, boutons, graphiques)
Private Sub ViderFeuille(ByVal ws As Worksheet)
    Dim k As Long
    On Error Resume Next
    ws.Unprotect
    For k = ws.Shapes.Count To 1 Step -1
        ws.Shapes(k).Delete
    Next k
    ws.Cells.Validation.Delete
    ws.Cells.UnMerge
    On Error GoTo 0
    ws.Cells.Clear
    ws.Cells.RowHeight = 15
    ws.Cells.ColumnWidth = 10
End Sub

' Ajoute un bouton standard qui lance une macro
Private Sub AjouterBouton(ByVal ws As Worksheet, ByVal cellule As String, ByVal texte As String, _
                          ByVal macro As String, ByVal largeur As Double)
    Dim c As Range, b As Object
    Set c = ws.Range(cellule)
    Set b = ws.Buttons.Add(c.Left + 2, c.Top + 2, largeur, c.Height - 4)
    b.Caption = texte
    b.OnAction = macro
End Sub

' Ligne d'en-tete de tableau (fond fonce, texte blanc)
Private Sub Entete(ByVal zone As Range, ByVal titres As Variant)
    zone.Value = titres
    zone.Font.Bold = True
    zone.Font.Color = vbWhite
    zone.Interior.Color = RGB(30, 41, 59)
End Sub

' Cellule a remplir par l'utilisateur (fond jaune clair + bordure)
Private Sub ChampSaisie(ByVal zone As Range)
    zone.Interior.Color = RGB(255, 251, 219)
    zone.Borders.LineStyle = xlContinuous
    zone.Borders.Color = RGB(203, 213, 225)
End Sub

' Liste deroulante sur une cellule
Private Sub Liste(ByVal c As Range, ByVal source As String)
    c.Validation.Delete
    c.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=source
End Sub

Private Function FeuilleExiste(ByVal nom As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nom)
    On Error GoTo 0
    FeuilleExiste = Not ws Is Nothing
End Function

Private Function FeuilleOuCree(ByVal nom As String) As Worksheet
    If Not FeuilleExiste(nom) Then
        ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)).Name = nom
    End If
    Set FeuilleOuCree = ThisWorkbook.Worksheets(nom)
End Function

Private Sub DefinirNom(ByVal nom As String, ByVal formule As String)
    On Error Resume Next
    ThisWorkbook.Names(nom).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nom, RefersTo:=formule
End Sub

Private Function DerniereLigne(ByVal ws As Worksheet, ByVal col As Long) As Long
    DerniereLigne = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' Numero de ligne d'un code dans la colonne A d'une feuille (0 si absent)
Private Function LigneDuCode(ByVal ws As Worksheet, ByVal code As String) As Long
    Dim i As Long
    code = Cle(code)
    If code = "" Then Exit Function
    For i = 2 To DerniereLigne(ws, 1)
        If Cle(ws.Cells(i, 1).Value) = code Then
            LigneDuCode = i
            Exit Function
        End If
    Next i
End Function

' Propose le code suivant : PROD-145 -> PROD-146
Private Function ProchainCode(ByVal nomFeuille As String, ByVal prefixe As String, ByVal nbChiffres As Long) As String
    Dim ws As Worksheet, i As Long, s As String, n As Long, maxi As Long
    Set ws = ThisWorkbook.Worksheets(nomFeuille)
    For i = 2 To DerniereLigne(ws, 1)
        s = Cle(ws.Cells(i, 1).Value)
        If Left(s, Len(prefixe)) = prefixe Then
            n = Val(Mid(s, Len(prefixe) + 1))
            If n > maxi Then maxi = n
        End If
    Next i
    ProchainCode = prefixe & Format(maxi + 1, String(nbChiffres, "0"))
End Function

Private Function LireProduits(ByRef produits As Variant) As Long
    Dim wp As Worksheet, derP As Long
    Set wp = ThisWorkbook.Worksheets(F_PROD)
    derP = DerniereLigne(wp, C_CODE)
    If derP < 2 Then Exit Function
    produits = wp.Range(wp.Cells(2, 1), wp.Cells(derP, NB_COL)).Value
    LireProduits = derP - 1
End Function

' Valeur d'un parametre (colonne B de Parametres), ou valeur par defaut
Private Function Param(ByVal ligne As Long, ByVal defaut As Variant) As Variant
    Dim v As Variant
    Param = defaut
    If Not FeuilleExiste(F_PARAM) Then Exit Function
    v = ThisWorkbook.Worksheets(F_PARAM).Cells(ligne, 2).Value
    If EstNombre(v) Or IsDate(v) Then Param = v
End Function

Private Function NomUtilisateur() As String
    If FeuilleExiste(F_PARAM) Then NomUtilisateur = Trim(Txt(ThisWorkbook.Worksheets(F_PARAM).Cells(P_USER, 2).Value))
    If NomUtilisateur = "" Then NomUtilisateur = Application.UserName
End Function

' Position d'une cle dans une Collection (0 si absente)
Private Function Position(ByVal col As Collection, ByVal texteCle As String) As Long
    On Error Resume Next
    Position = col(texteCle)
    If Err.Number <> 0 Then Position = 0
    On Error GoTo 0
End Function

' Texte nettoye en majuscules (sert a comparer des codes)
Private Function Cle(ByVal v As Variant) As String
    Cle = UCase(Trim(Txt(v)))
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Txt = "" Else Txt = CStr(v)
End Function

Private Function NumVal(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then NumVal = CDbl(v)
End Function

Private Function EstNombre(ByVal v As Variant) As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    EstNombre = IsNumeric(v)
End Function

' Arrondi a l'entier superieur (12,1 -> 13)
Private Function ArrondiSup(ByVal x As Double) As Double
    ArrondiSup = -Int(-Round(x, 6))
End Function
