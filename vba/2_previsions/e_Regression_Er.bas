Attribute VB_Name = "e_Regression_Er"
Option Explicit

'Les arguments ByRef permettent de renvoyer les statistiques de régression en plus du résultat de la fonction
Function regression_Er(rgR As Range, rgFonda As Range, rgMacro As Range, estimation As Integer, horizon As Integer, _
                       ByRef alpha As Double, ByRef t_alpha As Double, _
                       ByRef beta As Double, ByRef t_beta As Double, _
                       ByRef gamma As Double, ByRef t_gamma As Double, _
                       ByRef R2 As Double) As Double

    'r_cumule(t, t+h) = alpha + beta * Fonda(t) + gamma * Macro(t)
    
    Dim n_max As Integer            'Nombre max d'observation, c'est-à-dire "estimation - horizon"
    Dim n_valide As Integer         'Observations effectivement utilisables (normalement devrait être égale à n_max si pas de trou)
    Dim t As Integer                'Date courante dans la fenêtre d'estimation
    Dim h As Integer                'Compteur pour le cumul des rendements
    Dim cumul As Double             'Rendement cumulé de t à t+h
    Dim obs_valide As Boolean       'Vérifie si une cellule est vide dans l'estimation
    
    Dim wsTmp As Worksheet          'Feuille temporaire pour stocker Y et X avant LINEST
    Dim rg_Y As Range               'Pour mettre les rendements cumulés de t à t+h dans un range à mettre dans LINEST
    Dim rg_X As Range               'Pour mettre les variables explicatives de t dans un range à mettre dans LINEST
    
    Dim varFonda_fin As Double      'La dernière valeur de la variable fondamentale sur laquelle sera estimé Er avec le modèle économétrique
    Dim varMacro_fin As Double      'La dernière valeur de la variable macroéconomique sur laquelle sera estimé Er avec le modèle économétrique
    
    Dim resultat As Variant         'Résultat de la fonction LINEST
    
    
    'On associe la feuille de stockage temporaire
    Set wsTmp = ThisWorkbook.Worksheets("tmp_regression")
    wsTmp.Cells.Clear
    
    'On initialise le nombre max d'observation sur lesquelles on va calculer le rendement cumulé et le nombre d'observation valide _
    Il nous faut donc au maximum "estimation - horizon" rendements cumulés car les rendements cumulés sont calculés dans une fenêtre de "horizons" mois _
    On a donc besoin de l'horizon précédent toujours compris dans la fenêtre d'estimation (72 mois par défaut)
    n_max = estimation - horizon
    n_valide = 0
    
    'On calcule le rendement cumulé
    For t = 1 To n_max
    
        'On vérifie que fonda et macro sont renseignées à la date t (par sécurité)
        If rgFonda.Cells(t, 1).Value <> "" And rgMacro.Cells(t, 1).Value <> "" Then
            
            'On calcule le rendement cumulé de t+1 à t+horizon dans la fenêtre
            cumul = 1
            obs_valide = True
            
            For h = 1 To horizon
                
                'On vérifie que le rendement n'est pas vide
                If rgR.Cells(t + h, 1).Value <> "" Then
                    cumul = cumul * (1 + rgR.Cells(t + h, 1).Value)
                
                'Sinon on le signale dans la variable obs_valide
                Else
                    obs_valide = False
                End If
            Next h
            'Si la variable obs_valide est True alors rien à signaler, sinon ça veut dire que l'un des rendements contenait un trou donc on sort sans rien faire
            If obs_valide = True Then
            
                'On augmente le nombre d'observation utile
                n_valide = n_valide + 1
                
                'On garde en réserve le rendement et valeur des variables explicatives dans une feuille temporaire _
                Cette feuille est nécessaire car LINEST renvoie l'erreur 1004 avec des tableaux Variant ou Double
                wsTmp.Cells(n_valide, 1).Value = cumul - 1
                wsTmp.Cells(n_valide, 2).Value = rgFonda.Cells(t, 1).Value
                wsTmp.Cells(n_valide, 3).Value = rgMacro.Cells(t, 1).Value
            End If
        End If
    Next t
    
    'On définit les plages pour LINEST avec nos range propre (LINEST n'accepte ici que des plages)
    Set rg_Y = wsTmp.Cells(1, 1).Resize(n_valide, 1)
    Set rg_X = wsTmp.Cells(1, 2).Resize(n_valide, 2)

    'On lance la régression MCO (LINEST) à deux variables explicatives. _
    LINEST renvoie les coefficients dans l'ordre inverse des colonnes : macro ; fonda ; constante
    resultat = WorksheetFunction.LinEst(rg_Y, rg_X, True, True)
    
    gamma = resultat(1, 1)                              'Gamma de la formule
    t_gamma = Abs(resultat(1, 1) / resultat(2, 1))      'Représente le t de student de gamma en valeur absolue (macroéconomique)
    
    beta = resultat(1, 2)                               'Beta de la formule
    t_beta = Abs(resultat(1, 2) / resultat(2, 2))       'Représente le t de student de beta en valeur absolue (fondamentale)
    
    alpha = resultat(1, 3)                              'Alpha de la formule (donc la constante)
    t_alpha = Abs(resultat(1, 3) / resultat(2, 3))      'Représente le t de student de alpha en valeur absolue (la constante)
    
    R2 = resultat(3, 1)                                 'Le R2 du modèle
    
    
    'Enfin on vient récupérer les dernières valeurs de la fenêtre estimation pour estimer et prévoir Er en résultat de fonction
    varFonda_fin = rgFonda.Cells(rgFonda.Rows.Count, 1).Value
    varMacro_fin = rgMacro.Cells(rgMacro.Rows.Count, 1).Value
    
    'Vu que le modèle renvoie un rendement cumulé sur "horizon" mois, on le mensualise en divisant par "horizon" _
    Cette division approxime de manière arithmétique le rendement qui est censé être géométrique, mais cela n'impacte pas _
    les ordres de grandeur, donc l'impact sur l'optimisation est négligeable
    regression_Er = (alpha + (beta * varFonda_fin) + (gamma * varMacro_fin)) / horizon

End Function
