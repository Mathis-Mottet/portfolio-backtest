Attribute VB_Name = "A_Execution"
Option Explicit

Sub Execution_call()
    
    'On récupère les données et on s'arrête si l'utilisateur ne sélectionne pas de fichier ou si erreurs
    If recuperation = False Then
        Exit Sub
    End If
    
    'On appelle la procédure d'optimisation, qui lance Init_Opti avant de s'exécuter
    Call proc_Opti
    
    'On exporte
    If Exportation_resultat = False Then
        Exit Sub
    End If
End Sub


Sub recuperation_call()
    Call recuperation
End Sub

Sub Init_Opti_call()
    Call Init_Opti
End Sub

Sub proc_Opti_call()
    Call proc_Opti
    
End Sub

Sub Exportation_resultat_call()
    Call Exportation_resultat
End Sub
