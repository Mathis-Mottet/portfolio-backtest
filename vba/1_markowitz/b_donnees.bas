Attribute VB_Name = "b_donnees"
Option Explicit

Function recuperation() As Boolean
    
    Dim wb As Workbook              'Ce workbook
    Dim wsTot As Worksheet          'Feuille tot_ret
    Dim wsR As Worksheet            'Feuille rendements
    Dim wsOpt As Worksheet          'Feuille optimisation
    
    Dim univers As String           'L'univers
    
    Dim wbD As Workbook             'Le workbook data
    Dim wsD As Worksheet            'La feuille du workbook data en fonction de l'univers
    Dim chemin As Variant           'Le chemin de la base de donnée
    Dim nomFeuille As String        'Le nom de la feuille du workbook data en fonction de l'univers
    Dim premier_titre As String     'Le nom du premier titre
    
    Dim nbre As Integer                'Le nombre de titres
    Dim observ As Integer              'Le nombre d'observation
    
    Dim i As Integer                   'Compteur
    
    'On initialise
    recuperation = True
    Set wb = ThisWorkbook
    Set wsTot = wb.Worksheets("tot_ret")
    Set wsR = wb.Worksheets("rendements")
    Set wsOpt = wb.Worksheets("optimisation")
    univers = wsOpt.Range("univers").Value
    
    'On définit le nom de la feuille en fonction de l'univers spécifié
    If UCase(univers) = "S&P500" Then
        nomFeuille = "SP500_dec89-fev26"
    ElseIf UCase(univers) = "STOXX600" Then
        nomFeuille = "stoxx600_dec89_fev26_EUR"
    Else
        MsgBox "Veuillez corriger la cellule 'univers' : 'S&P500' ou 'STOXX600'."
        recuperation = False
        Exit Function
    End If
    
    'On vide la feuille tot_ret (variable globale)
    wsTot.Cells.Clear
    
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
    Set wsD = wbD.Worksheets(nomFeuille)
    On Error GoTo 0
    
    If wsD Is Nothing Then
        MsgBox "La feuille '" & nomFeuille & "' est introuvable."
        wbD.Close SaveChanges:=False
        recuperation = False
        Exit Function
    End If
    
    'On récupère le nom du premier titre
    premier_titre = wsD.Cells(1, 2).Value
    If premier_titre = "" Then
        MsgBox "Il n'y a aucun titre dans la feuille " & nomFeuille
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
    
    'On met le tout dans la feuille tot_ret mais sans la ligne 2 qui contient "TOT_RETURN_INDEX_NET_DVDS" pour la lisibilité
    wsTot.Cells(1, 2).Resize(1, nbre).Value = wsD.Cells(1, 2).Resize(1, nbre).Value
    wsTot.Cells(2, 1).Resize(observ, nbre + 1).Value = wsD.Cells(3, 1).Resize(observ, nbre + 1).Value
    
    'On crée une colonne et on déplace la dernière qui est celle de l'indice
    wsTot.Columns(2).Insert Shift:=xlToRight
    wsTot.Columns(nbre + 2).Cut Destination:=wsTot.Columns(2)
    
    'On ferme le fichier data
    wbD.Close SaveChanges:=False
    
    'On appelle nettoyage
    Call nettoyage
    
    'On appelle rendements
    Call rendements
    
End Function


Sub nettoyage()
    
    Dim wsTot As Worksheet
    Dim i As Long, j As Long, k As Long     'Compteur
    Dim nbre As Long                        'Nombre de titre
    Dim observ As Long                      'Nombre d'observation
    
    'On définit les variables globales
    Set wsTot = ThisWorkbook.Worksheets("tot_ret")
    
    'Le nombre de titres et d'observation
    nbre = wsTot.Cells(1, wsTot.Columns.Count).End(xlToLeft).Column - 1
    observ = wsTot.Cells(wsTot.Rows.Count, 1).End(xlUp).Row - 1
    
    'Initialiser i=2
    i = 2
    
    'Boucle sur les lignes
    Do
    
        'Compter le nombre d'actifs avec cotation à la date correspond ligne i
        k = WorksheetFunction.Count(wsTot.Cells(i, 2).Resize(1, nbre))
        
        'Si on a moins que le nombre de titre
        If k < nbre Then
            
            'Supprimer la ligne i
            wsTot.Rows(i).Delete
            
            'Ajuster i
            i = i - 1
            
        'fin du cas
        End If
        
        'Incrémentation de i
        i = i + 1
        
    Loop While wsTot.Cells(i, 1).Value <> ""
    
    'Mettre à jour le nombre d'observation pour le nettoyage des colonnes
    observ = wsTot.Cells(wsTot.Rows.Count, 1).End(xlUp).Row - 1
    
    'Initialiser j à 2
    j = 2
    
    'Boucle Do sur les actifs (compteur j)
    Do
    
        'Compter le nombre de rendements dans la colonne j
        k = WorksheetFunction.Count(wsTot.Cells(2, j).Resize(observ, 1))
        
        'Si le nombre d'observations est trop faible (moins de 72 + 6 mois : fenêtre d'estimation de 72 mois et horizon de 6 mois par défaut) _
        et on rajoute 1 pour avoir au moins 79 rendements
        If k < (72 + 6 + 1) Then
            
            'Supprimer la colonne
            wsTot.Columns(j).Delete
            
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
    wsTot.Cells.HorizontalAlignment = xlCenter
    wsTot.Cells.VerticalAlignment = xlCenter
    wsTot.Columns(1).NumberFormat = "dd/mm/yyyy"
    wsTot.Cells(2, 2).Resize(observ, nbre).NumberFormat = "#,##0.00"
    wsTot.Columns.AutoFit
    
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
    observ = wsTot.Cells(wsTot.Rows.Count, 1).End(xlUp).Row - 1    'Les prix commencent ligne 2 : on garde bien le dernier mois

    'La plage de données
    Set rg = wsTot.Cells(2, 2).Resize(observ, nbre)
    
    'Report des titres à partir de la colonne B
    wsR.Cells(1, 2).Resize(1, nbre).Value = rg(0, 1).Resize(1, nbre).Value
    
    'Report des dates à partir de la ligne 2, décalées de 1 car ce sont des rendements
    wsR.Cells(2, 1).Resize(observ - 1, 1).Value = rg(2, 0).Resize(observ - 1, 1).Value
    
    For i = 1 To rg.Columns.Count
        k = 1
        Do Until rg(k, i).Value <> ""
            k = k + 1
        Loop
        For j = k To observ - 1
            wsR.Cells(j + 1, i + 1).Value = rg(j + 1, i).Value / rg(j, i).Value - 1
        Next j
    Next i
    
    'Mise en forme
    wsR.Cells.HorizontalAlignment = xlCenter
    wsR.Cells.VerticalAlignment = xlCenter
    wsR.Columns(1).NumberFormat = "dd/mm/yyyy"
    wsR.Cells(2, 2).Resize(observ - 1, nbre).NumberFormat = "0.000%"
    wsR.Columns.AutoFit
    
End Sub
