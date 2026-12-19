Attribute VB_Name = "b_donnees"
Option Explicit

Function recuperation() As Boolean
    
    Dim wb As Workbook              'Ce workbook
    Dim wsTot As Worksheet          'Feuille tot_ret
    Dim wsR As Worksheet            'Feuille rendements
    Dim wsFonda As Worksheet        'Feuille variable fondamentale
    Dim wsMacro As Worksheet        'Feuille variable macroéconomique
    Dim wsOpt As Worksheet          'Feuille optimisation
    
    Dim univers As String           'L'univers
    Dim modele As Integer           'Le modèle choisi
    
    Dim varFonda As String          'Le nom de la variable fondamentale (dépend du modèle)
    Dim varMacro As String          'Le nom de la variable macroéconomique (dépend du modèle et de l'univers)
    
    Dim colonneVar As Integer       'Permet de récupérer la colonne des variables dans les feuilles de données pour import relatif
    
    Dim taux_10Y As String          'Le nom du taux long
    Dim taux_3M As String           'Le nom du taux court
    Dim rg_10Y As Range             'Range pour le taux long 10Y
    Dim rg_3M As Range              'Range pour le taux court 3M
    
    Dim wbD As Workbook                     'Le workbook data
    Dim wsD As Worksheet                    'La feuille du workbook data en fonction de l'univers
    Dim chemin As Variant                   'Le chemin de la base de donnée
    Dim feuille_secteur As String           'Le nom de la feuille des indicateurs des secteurs du workbook data en fonction de l'univers
    Dim feuille_macro As String             'Le nom de la feuille des indicateurs macro du workbook
    Dim premier_titre As String             'Le nom du premier titre
    
    Dim nbre As Integer                'Le nombre de titres
    Dim observ As Integer              'Le nombre d'observation
    
    Dim i As Integer                   'Compteur
    
    'On initialise
    recuperation = True
    Set wb = ThisWorkbook
    Set wsTot = wb.Worksheets("tot_ret")
    Set wsR = wb.Worksheets("rendements")
    Set wsFonda = wb.Worksheets("var_fonda")
    Set wsMacro = wb.Worksheets("var_macro")
    Set wsOpt = wb.Worksheets("optimisation")
    univers = wsOpt.Range("univers").Value
    modele = wsOpt.Range("modele").Value
    
    'On définit le nom de la feuille en fonction de l'univers spécifié
    If UCase(univers) = "S&P500" Then
        feuille_secteur = "SP500_dec89-fev26"
    ElseIf UCase(univers) = "STOXX600" Then
        feuille_secteur = "stoxx600_dec89_fev26_EUR"
    Else
        MsgBox "Veuillez corriger la cellule 'univers' : 'S&P500' ou 'STOXX600'."
        recuperation = False
        Exit Function
    End If
    
    'On définit les variables fonda et macro en fonction du modèle choisi
    If modele = 1 Then
        varFonda = wsOpt.Range("modele_" & modele).Cells(1, 2).Value
        varMacro = "Spread" 'La disjonction de cas USA/Europe sera faite après
    ElseIf modele = 2 Then
        varFonda = wsOpt.Range("modele_" & modele).Cells(1, 2).Value
        varMacro = "CLI"    'La disjonction de cas USA/Europe sera faite après
    Else
        MsgBox "Veuillez corriger la cellule 'modèle' : 1 ou 2."
        recuperation = False
        Exit Function
    End If
    
    'On vide les feuilles
    wsTot.Cells.Clear
    wsFonda.Cells.Clear
    wsMacro.Cells.Clear
    
    'On associe wbD au workbook data s'il est déjà ouvert
    On Error Resume Next
    Set wbD = Workbooks("Data.xlsx")
    On Error GoTo 0
    
    'S'il est fermé on l'ouvre
    If wbD Is Nothing Then
        chemin = Application.GetOpenFilename("Fichiers Excel (*.xlsx), *.xlsx", Title:="Sélectionnez le fichier Excel 'Data.xlsx'")
        If chemin = False Then
            recuperation = False
            Exit Function
        End If
        Set wbD = Workbooks.Open(chemin)
    End If
    
    'On associe à la feuille correspondant au bon univers en gérant les erreurs
    On Error Resume Next
    Set wsD = wbD.Worksheets(feuille_secteur)
    On Error GoTo 0
    
    If wsD Is Nothing Then
        MsgBox "La feuille '" & feuille_secteur & "' est introuvable."
        wbD.Close SaveChanges:=False
        recuperation = False
        Exit Function
    End If
    
    'On récupère le nom du premier titre
    premier_titre = wsD.Cells(1, 2).Value
    If premier_titre = "" Then
        MsgBox "Il n'y a aucun titre dans la feuille " & feuille_secteur
        wbD.Close SaveChanges:=False
        recuperation = False
        Exit Function
    End If
    
    'On cherche à retrouver le premier titre, ce qui signifie qu'on a passé en revue tous les titres
    i = 1
    Do While wsD.Cells(1, 2 + i).Value <> premier_titre
        i = i + 1
    Loop
    nbre = i
    
    'On définit le nombre d'observations
    observ = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row - 2
    
    'On met en forme les noms dans tot_ret et var_fonda qui sont les mêmes
    wsTot.Cells(1, 2).Resize(1, nbre).Value = wsD.Cells(1, 2).Resize(1, nbre).Value
    wsFonda.Cells(1, 2).Resize(1, nbre).Value = wsD.Cells(1, 2).Resize(1, nbre).Value
    
    'On met en forme les dates dans tot_ret, var_fonda et var_macro qui sont les mêmes
    wsTot.Cells(2, 1).Resize(observ + 1, 1).Value = wsD.Cells(2, 1).Resize(observ + 1, 1).Value
    wsFonda.Cells(2, 1).Resize(observ + 1, 1).Value = wsD.Cells(2, 1).Resize(observ + 1, 1).Value
    wsMacro.Cells(2, 1).Resize(observ + 1, 1).Value = wsD.Cells(2, 1).Resize(observ + 1, 1).Value
    
    'On vient récuperer les valeurs de "TOT_RETURN_INDEX_NET_DVDS" et les mettre dans tot_return en gardant l'en-tête par clarté
    colonneVar = WorksheetFunction.Match("TOT_RETURN_INDEX_NET_DVDS", wsD.Rows(2), 0)
    wsTot.Cells(2, 2).Resize(observ + 1, nbre).Value = wsD.Cells(2, colonneVar).Resize(observ + 1, nbre).Value
    
    'On fait de même pour la variable fondamentale
    colonneVar = Application.Match(varFonda, wsD.Rows(2), 0)
    wsFonda.Cells(2, 2).Resize(observ + 1, nbre).Value = wsD.Cells(2, colonneVar).Resize(observ + 1, nbre).Value
    
    'On ré-affecte wsD à la feuille des variables macroéconomiques
    On Error Resume Next
    Set wsD = wbD.Worksheets("indicateurs_macros")
    On Error GoTo 0
    
    If wsD Is Nothing Then
        MsgBox "La feuille 'indicateurs_macros' est introuvable."
        wbD.Close SaveChanges:=False
        recuperation = False
        Exit Function
    End If
    
    'On vient s'occuper de la variable macroéconomique plus compliquée à rechercher
    If varMacro = "Spread" Then
        
        'USA
        If UCase(univers) = "S&P500" Then
            
            'On définit le nom des taux de l'univers
            taux_10Y = "USGG10YR Index"
            taux_3M = "USBMMY3M Index"
            
            'On vient chercher le range du taux long avec la bonne colonne
            colonneVar = Application.Match(taux_10Y, wsD.Rows(2), 0)
            Set rg_10Y = wsD.Cells(3, colonneVar).Resize(observ, 1)
            
            'On vient chercher le range du taux court avec la bonne colonne
            colonneVar = Application.Match(taux_3M, wsD.Rows(2), 0)
            Set rg_3M = wsD.Cells(3, colonneVar).Resize(observ, 1)
            
            'On définit l'en-tête dans la feuille var_macro
            wsMacro.Cells(1, 2).Value = "Spread taux USA 10Y-3M"
            wsMacro.Cells(2, 2).Value = taux_10Y & " - " & taux_3M
            
            'On calcule la différence seulement si aucun des taux est vide sinon ça n'a pas de sens
            For i = 1 To observ
                If rg_10Y.Cells(i, 1).Value = "" Or rg_3M.Cells(i, 1).Value = "" Then
                    wsMacro.Cells(i + 2, 2).Value = ""
                Else
                    wsMacro.Cells(i + 2, 2).Value = rg_10Y.Cells(i, 1).Value - rg_3M.Cells(i, 1).Value
                End If
            Next i
        
        'Europe
        ElseIf UCase(univers) = "STOXX600" Then
            
            'On définit le nom des taux de l'univers
            taux_10Y = "GDBR10 Index"
            taux_3M = "GTDEM3M Govt"
            
            'On vient chercher le range du taux long avec la bonne colonne
            colonneVar = WorksheetFunction.Match(taux_10Y, wsD.Rows(2), 0)
            Set rg_10Y = wsD.Cells(3, colonneVar).Resize(observ, 1)
            
            'On vient chercher le range du taux court avec la bonne colonne
            colonneVar = WorksheetFunction.Match(taux_3M, wsD.Rows(2), 0)
            Set rg_3M = wsD.Cells(3, colonneVar).Resize(observ, 1)
            
            'On définit l'en-tête dans la feuille var_macro
            wsMacro.Cells(1, 2).Value = "Spread taux allemand 10Y-3M"
            wsMacro.Cells(2, 2).Value = taux_10Y & " - " & taux_3M
            
            'On calcule la différence seulement si aucun des taux est vide sinon ça n'a pas de sens
            For i = 1 To observ
                If rg_10Y.Cells(i, 1).Value = "" Or rg_3M.Cells(i, 1).Value = "" Then
                    wsMacro.Cells(i + 2, 2).Value = ""
                Else
                    wsMacro.Cells(i + 2, 2).Value = rg_10Y.Cells(i, 1).Value - rg_3M.Cells(i, 1).Value
                End If
            Next i
        End If
    
    ElseIf varMacro = "CLI" Then
        
        'USA
        If UCase(univers) = "S&P500" Then
            colonneVar = Application.Match("OEUSKLAC Index", wsD.Rows(2), 0)
            wsMacro.Cells(1, 2).Resize(observ + 2, 1).Value = wsD.Cells(1, colonneVar).Resize(observ + 2, 1).Value
        
        'Europe
        ElseIf UCase(univers) = "STOXX600" Then
            colonneVar = Application.Match("OEOEKLAC Index", wsD.Rows(2), 0)
            wsMacro.Cells(1, 2).Resize(observ + 2, 1).Value = wsD.Cells(1, colonneVar).Resize(observ + 2, 1).Value
        End If
    End If
    
    'On crée une colonne et on déplace la dernière qui est celle de l'indice dans les deux feuilles tot_ret et var_fonda
    wsTot.Columns(2).Insert Shift:=xlToRight
    wsTot.Columns(nbre + 2).Cut Destination:=wsTot.Columns(2)
    
    wsFonda.Columns(2).Insert Shift:=xlToRight
    wsFonda.Columns(nbre + 2).Cut Destination:=wsFonda.Columns(2)
    
    'On ferme le fichier data
    wbD.Close SaveChanges:=False
    
    'On appelle nettoyage
    Call nettoyage
    
    'On appelle rendements
    Call rendements
    
End Function


Sub nettoyage()
    
    Dim wb As Workbook
    Dim ws As Variant
    Dim wsTot As Worksheet
    Dim wsFonda As Worksheet
    Dim wsMacro As Worksheet
    Dim wsOpt As Worksheet
    Dim i As Long, j As Long, k As Long     'Compteur
    Dim nbre As Long                        'Nombre de titre
    Dim observ As Long                      'Nombre d'observation
    Dim condition As Integer
    
    'On définit les variables
    Set wb = ThisWorkbook
    Set wsTot = wb.Worksheets("tot_ret")
    Set wsFonda = wb.Worksheets("var_fonda")
    Set wsMacro = wb.Worksheets("var_macro")
    Set wsOpt = wb.Worksheets("optimisation")
    
    'Le nombre de titres et d'observation
    nbre = wsTot.Cells(1, wsTot.Columns.Count).End(xlToLeft).Column - 1
    observ = wsTot.Cells(wsTot.Rows.Count, 1).End(xlUp).Row - 2
    
    'On ajoute une condition différente à l'Europe et aux USA car les ratios ont des historiques très courts _
    Sinon, il faudrait retirer S5SSEQX (semi-conducteurs) aux USA ; en Europe, seul SX86P est retiré
    If UCase(wsOpt.Range("univers").Value) = "S&P500" Then
        condition = nbre
    Else
        condition = Int(nbre * 0.9)
    End If
    
    'Initialiser i=3
    i = 3
    
    'Boucle sur les lignes
    Do
    
        'Compter le nombre d'actifs avec cotation à la date correspond ligne i en prenant le minimum des 2 feuilles sectorielles
        k = WorksheetFunction.Count(wsTot.Cells(i, 2).Resize(1, nbre))
        k = WorksheetFunction.Min(k, WorksheetFunction.Count(wsFonda.Cells(i, 2).Resize(1, nbre)))
        
        'Si on a moins que le nombre de titre ou que la variable macroéconomique est vide
        If k < condition Or wsMacro.Cells(i, 2).Value = "" Then
            
            'Supprimer la ligne i
            wsTot.Rows(i).Delete
            wsFonda.Rows(i).Delete
            wsMacro.Rows(i).Delete
            
            'Ajuster i
            i = i - 1
            
        'fin du cas
        End If
        
        'Incrémentation de i
        i = i + 1
        
    Loop While wsTot.Cells(i, 1).Value <> ""
    
    'Mettre à jour le nombre d'observation pour le nettoyage des colonnes
    observ = wsTot.Cells(wsTot.Rows.Count, 1).End(xlUp).Row - 2
    
    'Initialiser j à 2
    j = 2
    
    'Boucle Do sur les actifs (compteur j)
    Do
    
        'Compter le nombre de rendements dans la colonne j
        k = WorksheetFunction.Count(wsTot.Cells(3, j).Resize(observ, 1))
        k = WorksheetFunction.Min(k, WorksheetFunction.Count(wsFonda.Cells(3, j).Resize(observ, 1)))
        
        'On enlève l'éventuel secteur qui a un début de cotation trop récent. Sinon la régression échoue.
        If k < observ Then
            
            'Supprimer la colonne
            wsTot.Columns(j).Delete
            wsFonda.Columns(j).Delete
            
            'Ajustement de j
            j = j - 1
            
        'fin de ce cas
        End If
        
        'Incrémentation de j
        j = j + 1
        
    'fin de la boucle
    Loop While wsTot.Cells(1, j).Value <> ""
    
    'Redéfinir le nombre de titres
    nbre = wsTot.Cells(1, wsTot.Columns.Count).End(xlToLeft).Column - 1
    
    'On met en forme
    For Each ws In Array(wsTot, wsFonda, wsMacro)
        ws.Cells.HorizontalAlignment = xlCenter
        ws.Cells.VerticalAlignment = xlCenter
        ws.Columns(1).NumberFormat = "dd/mm/yyyy"
        ws.Columns.AutoFit
    Next ws

    'Formats spécifiques par feuille
    wsTot.Cells(3, 2).Resize(observ, nbre).NumberFormat = "#,##0.000"
    wsFonda.Cells(3, 2).Resize(observ, nbre * 2).NumberFormat = "#,##0.000"
    wsMacro.Cells(3, 2).Resize(observ, 2).NumberFormat = "#,##0.000"
    
End Sub


Sub rendements()
    
    Dim wb As Workbook
    Dim wsTot As Worksheet
    Dim wsR As Worksheet
    Dim nbre As Integer
    Dim observ As Integer
    Dim rg As Range
    Dim i As Integer, j As Integer, k As Integer
    
    'On initialise
    Set wb = ThisWorkbook
    Set wsTot = wb.Worksheets("tot_ret")
    Set wsR = wb.Worksheets("rendements")
    
    'On vide
    wsR.Cells.Clear
    
    'Le nombre de titres et d'observation
    nbre = wsTot.Cells(1, wsTot.Columns.Count).End(xlToLeft).Column - 1
    observ = wsTot.Cells(wsTot.Rows.Count, 1).End(xlUp).Row - 2
    
    'La plage de données
    Set rg = wsTot.Cells(3, 2).Resize(observ, nbre)
    
    'Report des titres à partir de la colonne B
    wsR.Cells(1, 1).Resize(2, nbre + 1).Value = wsTot.Cells(1, 1).Resize(2, nbre + 1).Value
    
    'Report des dates à partir de la ligne 2, décalées de 1 car ce sont des rendements
    wsR.Cells(3, 1).Resize(observ - 1, 1).Value = rg(2, 0).Resize(observ - 1, 1).Value
    
    For i = 1 To rg.Columns.Count
        k = 1
        Do Until rg(k, i).Value <> ""
            k = k + 1
        Loop
        For j = k To observ - 1
            wsR.Cells(j + 2, i + 1).Value = rg(j + 1, i).Value / rg(j, i).Value - 1
        Next j
    Next i
    
    'Mise en forme
    wsR.Cells.HorizontalAlignment = xlCenter
    wsR.Cells.VerticalAlignment = xlCenter
    wsR.Columns(1).NumberFormat = "dd/mm/yyyy"
    wsR.Cells(3, 2).Resize(observ - 1, nbre).NumberFormat = "0.000%"
    wsR.Columns.AutoFit
    
End Sub
