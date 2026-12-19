Attribute VB_Name = "z_fonctions"
Option Explicit

'Maximum drawdown d'une série de valeurs
Function MaxDrawdown(rg As Range) As Double
    
    Dim i As Integer        'Compteurs
    Dim peak As Double      'Le peak
    Dim DD As Double        'Le drawdown de la période
    Dim maxDD As Double     'Le maxdrawdown
    
    'On initialise le peak et le maxDD
    peak = rg.Cells(1, 1).Value
    maxDD = 0
    
    'On boucle a partir de la première cellule non vide
     For i = 1 To rg.Rows.Count
        
        'Si la valeur actuelle dépasse le dernier peak cela signifie que le drawdown précédent est terminé
        If rg.Cells(i, 1).Value > peak Then
            
            'Un nouveau peak vient d'être atteint
            peak = rg.Cells(i, 1).Value
        
        End If
        
        'Le drawdown de la période i
        DD = 1 - rg.Cells(i, 1).Value / peak
        
        'On compare et récupère le max
        maxDD = WorksheetFunction.Max(maxDD, DD)
        
    Next i
    
    'On renvoie
    MaxDrawdown = maxDD
    
End Function

'Fonction qui permet de calculer le HHI donc un indice de diversification d'un portefeuille entre 0 (infiniment diversifié) et 1 (pas diversifié). Il s'adapte quand la VAD est autorisée
Function HHI_moyen(rg As Range, VAD As Variant) As Double
    
    Dim total As Double             'Le total représente la somme des HHI par ligne
    Dim somme_abs As Double         'La somme en valeur absolue de la part de chaque indice en ligne (peut dépasser 1 donc en VAD)
    Dim i As Long, j As Long        'Compteur ligne et colonne
    
    total = 0
    'On boucle sur chaque ligne du range
    For i = 1 To rg.Rows.Count
        somme_abs = 0
        
        'On détermine la somme en abs de la part de portefeuille
        For j = 1 To rg.Columns.Count
            somme_abs = somme_abs + Abs(rg.Cells(i, j).Value)
        Next j
        
        'Sécurité contre la division par 0
        If somme_abs <> 0 Then
            
            'On boucle sur les colonnes pour calculer le HHI de la ligne
            For j = 1 To rg.Columns.Count
                
                'On fait un disjonction de cas si la VAD est autorisée
                If VAD = True Then
                
                    'On cumul les parts au carré (formule du HHI donc) en normalisant car VAD = True donc parts >1
                    total = total + (rg.Cells(i, j).Value / somme_abs) ^ 2
                Else
                    'On cumul les parts au carré (formule du HHI donc) avec des parts déjà égale à <1 si VAD = False
                    total = total + rg.Cells(i, j).Value ^ 2
                End If
            Next j
        End If
    Next i
    
    'On retourne la moyenne
    HHI_moyen = total / rg.Rows.Count
End Function
