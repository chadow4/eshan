' =============================================================
' MODULE VBA - Gestion d'inventaire
' Projet : Programmation et Finance de Marché - Session 2
' Description : Macros pour automatiser la gestion des stocks
' =============================================================

' ---------------------------------------------------------
' Constantes globales
' ---------------------------------------------------------
Const ONGLET_INVENTAIRE As String = "Inventaire"
Const ONGLET_SAISIE     As String = "Saisie"

' Colonnes du tableau d'inventaire (dans l'ordre)
Const COL_NOM       As Integer = 1  ' Nom du produit
Const COL_QTY       As Integer = 2  ' Quantité en stock
Const COL_SEUIL     As Integer = 3  ' Seuil de réapprovisionnement
Const COL_CMD       As Integer = 4  ' Quantité commandée
Const COL_STATUT    As Integer = 5  ' Statut de commande
Const COL_COUT      As Integer = 6  ' Coût unitaire d'achat (€)
Const COL_VALO      As Integer = 7  ' Valorisation du stock (€)
Const COL_PVENTE    As Integer = 8  ' Prix de vente estimé (€)

' Ligne de départ des données (ligne 1 = en-tête, données à partir de la ligne 3)
Const LIGNE_DEBUT   As Integer = 3
' Ligne où afficher la valorisation totale
Const LIGNE_TOTAL   As Integer = 1

' =============================================================
' MACRO 1 : AjouterProduit
' Lit les données saisies dans l'onglet "Saisie" et les ajoute
' à la dernière ligne libre du tableau d'inventaire.
' =============================================================
Sub AjouterProduit()

    Dim wsInventaire As Worksheet
    Dim wsSaisie     As Worksheet
    Dim derniereLigne As Long
    Dim nom          As String
    Dim qty          As Long
    Dim seuil        As Long
    Dim cmd          As Long
    Dim cout         As Double
    Dim pvente       As Double

    ' Récupérer les feuilles
    On Error GoTo ErreurFeuille
    Set wsInventaire = ThisWorkbook.Sheets(ONGLET_INVENTAIRE)
    Set wsSaisie     = ThisWorkbook.Sheets(ONGLET_SAISIE)
    On Error GoTo 0

    ' Lire les valeurs depuis l'onglet Saisie (colonne B, lignes 2 à 7)
    nom    = Trim(CStr(wsSaisie.Range("B2").Value))
    qty    = CLng(wsSaisie.Range("B3").Value)
    seuil  = CLng(wsSaisie.Range("B4").Value)
    cmd    = CLng(wsSaisie.Range("B5").Value)
    cout   = CDbl(wsSaisie.Range("B6").Value)
    pvente = CDbl(wsSaisie.Range("B7").Value)

    ' Vérifier que le nom n'est pas vide
    If nom = "" Then
        MsgBox "Le nom du produit est vide. Veuillez remplir la feuille Saisie.", _
               vbExclamation, "Erreur de saisie"
        Exit Sub
    End If

    ' Trouver la première ligne vide dans le tableau d'inventaire
    derniereLigne = wsInventaire.Cells(wsInventaire.Rows.Count, COL_NOM).End(xlUp).Row + 1
    If derniereLigne < LIGNE_DEBUT Then derniereLigne = LIGNE_DEBUT

    ' Écrire les données dans l'inventaire
    With wsInventaire
        .Cells(derniereLigne, COL_NOM).Value   = nom
        .Cells(derniereLigne, COL_QTY).Value   = qty
        .Cells(derniereLigne, COL_SEUIL).Value = seuil
        .Cells(derniereLigne, COL_CMD).Value   = cmd
        .Cells(derniereLigne, COL_COUT).Value  = cout
        .Cells(derniereLigne, COL_PVENTE).Value = pvente
    End With

    ' Calculer la valorisation et le statut pour la nouvelle ligne
    Call MettreAJourLigne(wsInventaire, derniereLigne)

    ' Recalculer la valorisation totale
    Call CalculerValorisationTotale

    MsgBox "Produit """ & nom & """ ajouté avec succès !", vbInformation, "Ajout réussi"
    Exit Sub

ErreurFeuille:
    MsgBox "Erreur : impossible de trouver les feuilles '" & ONGLET_INVENTAIRE & _
           "' ou '" & ONGLET_SAISIE & "'.", vbCritical, "Erreur"
End Sub


' =============================================================
' MACRO 2 : AlerteReapprovisionnement
' Parcourt l'inventaire, met en rouge les lignes en dessous
' du seuil et met à jour le statut de chaque produit.
' =============================================================
Sub AlerteReapprovisionnement()

    Dim ws           As Worksheet
    Dim derniereLigne As Long
    Dim i            As Long
    Dim qty          As Long
    Dim seuil        As Long
    Dim nbAlertes    As Integer
    Dim msgAlerte    As String

    On Error GoTo ErreurFeuille
    Set ws = ThisWorkbook.Sheets(ONGLET_INVENTAIRE)
    On Error GoTo 0

    ' Trouver la dernière ligne de données
    derniereLigne = ws.Cells(ws.Rows.Count, COL_NOM).End(xlUp).Row
    If derniereLigne < LIGNE_DEBUT Then
        MsgBox "Le tableau d'inventaire est vide.", vbInformation, "Inventaire vide"
        Exit Sub
    End If

    nbAlertes = 0
    msgAlerte = ""

    ' Parcourir chaque ligne de données
    For i = LIGNE_DEBUT To derniereLigne

        ' Ignorer les lignes avec un nom vide
        If Trim(CStr(ws.Cells(i, COL_NOM).Value)) = "" Then GoTo SuiteBoucle

        ' Récupérer quantité et seuil en sécurisant les types
        qty   = CLng(ValeurOuZero(ws.Cells(i, COL_QTY).Value))
        seuil = CLng(ValeurOuZero(ws.Cells(i, COL_SEUIL).Value))

        ' Réinitialiser la couleur de fond (blanc)
        ws.Rows(i).Interior.ColorIndex = xlNone

        ' Mettre à jour le statut et colorier si nécessaire
        If qty = 0 Then
            ws.Cells(i, COL_STATUT).Value = "Rupture de stock"
            ws.Rows(i).Interior.Color = RGB(255, 0, 0)   ' Rouge vif
            nbAlertes = nbAlertes + 1
            msgAlerte = msgAlerte & "  - " & ws.Cells(i, COL_NOM).Value & " (rupture)" & Chr(10)

        ElseIf qty < seuil Then
            ws.Cells(i, COL_STATUT).Value = "Réapprovisionnement nécessaire"
            ws.Rows(i).Interior.Color = RGB(255, 165, 0) ' Orange
            nbAlertes = nbAlertes + 1
            msgAlerte = msgAlerte & "  - " & ws.Cells(i, COL_NOM).Value & _
                        " (stock: " & qty & " / seuil: " & seuil & ")" & Chr(10)

        Else
            ws.Cells(i, COL_STATUT).Value = "Ok"
        End If

SuiteBoucle:
    Next i

    ' Afficher le résultat à l'utilisateur
    If nbAlertes = 0 Then
        MsgBox "Tous les stocks sont suffisants.", vbInformation, "Alerte stocks"
    Else
        MsgBox nbAlertes & " produit(s) en alerte :" & Chr(10) & msgAlerte, _
               vbExclamation, "Alerte réapprovisionnement"
    End If

    Exit Sub

ErreurFeuille:
    MsgBox "Erreur : feuille '" & ONGLET_INVENTAIRE & "' introuvable.", vbCritical, "Erreur"
End Sub


' =============================================================
' MACRO 3 : CalculerValorisationTotale
' Calcule la valorisation (Qté × Coût unitaire) de chaque ligne
' et affiche la somme totale au-dessus du tableau (ligne 1).
' =============================================================
Sub CalculerValorisationTotale()

    Dim ws            As Worksheet
    Dim derniereLigne As Long
    Dim i             As Long
    Dim qty           As Double
    Dim cout          As Double
    Dim totalValo     As Double

    On Error GoTo ErreurFeuille
    Set ws = ThisWorkbook.Sheets(ONGLET_INVENTAIRE)
    On Error GoTo 0

    derniereLigne = ws.Cells(ws.Rows.Count, COL_NOM).End(xlUp).Row
    totalValo = 0

    ' Calculer la valorisation ligne par ligne
    For i = LIGNE_DEBUT To derniereLigne
        If Trim(CStr(ws.Cells(i, COL_NOM).Value)) = "" Then GoTo SuiteBoucle2

        qty  = ValeurOuZero(ws.Cells(i, COL_QTY).Value)
        cout = ValeurOuZero(ws.Cells(i, COL_COUT).Value)

        ' Écrire la valorisation dans la colonne dédiée
        ws.Cells(i, COL_VALO).Value = qty * cout
        totalValo = totalValo + (qty * cout)

SuiteBoucle2:
    Next i

    ' Afficher la valorisation totale en ligne 1
    ws.Cells(LIGNE_TOTAL, COL_NOM).Value   = "Valorisation totale des stocks :"
    ws.Cells(LIGNE_TOTAL, COL_VALO).Value  = totalValo
    ws.Cells(LIGNE_TOTAL, COL_VALO).NumberFormat = "#,##0.00 €"
    ws.Cells(LIGNE_TOTAL, COL_NOM).Font.Bold = True

    Exit Sub

ErreurFeuille:
    MsgBox "Erreur : feuille '" & ONGLET_INVENTAIRE & "' introuvable.", vbCritical, "Erreur"
End Sub


' =============================================================
' FONCTION : EstimerManqueAGagner
' Calcule le manque à gagner pour une ligne donnée.
' Paramètres : qty (stock actuel), seuil, pvente (prix de vente)
' Retourne : montant du manque à gagner (0 si stock suffisant)
' =============================================================
Function EstimerManqueAGagner(qty As Long, seuil As Long, pvente As Double) As Double
    Dim uniteManquantes As Long

    If qty < seuil Then
        uniteManquantes = seuil - qty
        EstimerManqueAGagner = uniteManquantes * pvente
    Else
        EstimerManqueAGagner = 0
    End If
End Function


' =============================================================
' MACRO 4 : GenererRapport
' Exporte les produits en dessous du seuil dans un fichier Excel
' nommé "rapport_reappro_AAAAMMJJ.xlsx" à côté du classeur.
' =============================================================
Sub GenererRapport()

    Dim ws            As Worksheet
    Dim wbRapport     As Workbook
    Dim wsRapport     As Worksheet
    Dim derniereLigne As Long
    Dim ligneRapport  As Long
    Dim i             As Long
    Dim qty           As Long
    Dim seuil         As Long
    Dim cout          As Double
    Dim pvente        As Double
    Dim nomFichier    As String
    Dim cheminFichier As String

    On Error GoTo ErreurFeuille
    Set ws = ThisWorkbook.Sheets(ONGLET_INVENTAIRE)
    On Error GoTo 0

    ' Nom du fichier avec la date du jour
    nomFichier    = "rapport_reappro_" & Format(Now, "YYYYMMDD") & ".xlsx"
    cheminFichier = ThisWorkbook.Path & "\" & nomFichier

    ' Créer un nouveau classeur pour le rapport
    Set wbRapport = Workbooks.Add
    Set wsRapport = wbRapport.Sheets(1)
    wsRapport.Name = "Rapport"

    ' En-têtes du rapport
    wsRapport.Cells(1, 1).Value = "Produit"
    wsRapport.Cells(1, 2).Value = "Quantité en stock"
    wsRapport.Cells(1, 3).Value = "Seuil"
    wsRapport.Cells(1, 4).Value = "Unités manquantes"
    wsRapport.Cells(1, 5).Value = "Valorisation (€)"
    wsRapport.Cells(1, 6).Value = "Manque à gagner (€)"
    wsRapport.Rows(1).Font.Bold = True

    derniereLigne = ws.Cells(ws.Rows.Count, COL_NOM).End(xlUp).Row
    ligneRapport  = 2

    ' Copier uniquement les lignes en alerte
    For i = LIGNE_DEBUT To derniereLigne
        If Trim(CStr(ws.Cells(i, COL_NOM).Value)) = "" Then GoTo SuiteBoucle3

        qty    = CLng(ValeurOuZero(ws.Cells(i, COL_QTY).Value))
        seuil  = CLng(ValeurOuZero(ws.Cells(i, COL_SEUIL).Value))
        cout   = ValeurOuZero(ws.Cells(i, COL_COUT).Value)
        pvente = ValeurOuZero(ws.Cells(i, COL_PVENTE).Value)

        ' N'inclure que les produits sous le seuil ou en rupture
        If qty < seuil Then
            wsRapport.Cells(ligneRapport, 1).Value = ws.Cells(i, COL_NOM).Value
            wsRapport.Cells(ligneRapport, 2).Value = qty
            wsRapport.Cells(ligneRapport, 3).Value = seuil
            wsRapport.Cells(ligneRapport, 4).Value = seuil - qty
            wsRapport.Cells(ligneRapport, 5).Value = qty * cout
            wsRapport.Cells(ligneRapport, 6).Value = EstimerManqueAGagner(qty, seuil, pvente)
            ligneRapport = ligneRapport + 1
        End If

SuiteBoucle3:
    Next i

    ' Ajuster la largeur des colonnes automatiquement
    wsRapport.Columns("A:F").AutoFit

    ' Sauvegarder et fermer le fichier rapport
    Application.DisplayAlerts = False
    wbRapport.SaveAs Filename:=cheminFichier, FileFormat:=xlOpenXMLWorkbook
    wbRapport.Close
    Application.DisplayAlerts = True

    MsgBox "Rapport généré : " & cheminFichier, vbInformation, "Rapport créé"
    Exit Sub

ErreurFeuille:
    MsgBox "Erreur lors de la génération du rapport : " & Err.Description, vbCritical, "Erreur"
End Sub


' =============================================================
' FONCTION UTILITAIRE : ValeurOuZero
' Retourne la valeur numérique d'une cellule ou 0 si vide/erreur.
' Evite les crashs sur les cellules vides ou mal saisies.
' =============================================================
Function ValeurOuZero(celluleValeur As Variant) As Double
    If IsEmpty(celluleValeur) Or IsError(celluleValeur) Or celluleValeur = "" Then
        ValeurOuZero = 0
    ElseIf IsNumeric(celluleValeur) Then
        ValeurOuZero = CDbl(celluleValeur)
    Else
        ValeurOuZero = 0
    End If
End Function


' =============================================================
' SOUS-PROCÉDURE PRIVÉE : MettreAJourLigne
' Recalcule la valorisation et le statut d'une ligne donnée.
' =============================================================
Private Sub MettreAJourLigne(ws As Worksheet, ligne As Long)
    Dim qty   As Long
    Dim seuil As Long
    Dim cout  As Double

    qty   = CLng(ValeurOuZero(ws.Cells(ligne, COL_QTY).Value))
    seuil = CLng(ValeurOuZero(ws.Cells(ligne, COL_SEUIL).Value))
    cout  = ValeurOuZero(ws.Cells(ligne, COL_COUT).Value)

    ' Valorisation
    ws.Cells(ligne, COL_VALO).Value = qty * cout

    ' Statut initial (l'alerte couleur se fera via AlerteReapprovisionnement)
    If qty = 0 Then
        ws.Cells(ligne, COL_STATUT).Value = "Rupture de stock"
    ElseIf qty < seuil Then
        ws.Cells(ligne, COL_STATUT).Value = "Réapprovisionnement nécessaire"
    Else
        ws.Cells(ligne, COL_STATUT).Value = "Ok"
    End If
End Sub
