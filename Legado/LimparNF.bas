Attribute VB_Name = "LimparNF"
Option Explicit

Public Sub Apagar_dadosNFE()

Dim Result As VbMsgBoxResult

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatórioNF.Activate
    
    Result = MsgBox("Tem certeza que deseja limpar  todos os dados?" & vbCrLf & _
                    "Essa ação não pode ser desfeita.", vbExclamation + vbYesNo, "Limpar Dados?")
                    
        If Result = vbYes Then
        
            RelatórioNF.ShowAllData
            
            RelatórioNF.Rows("3:" & Rows.Count).ClearContents
            
            RelatórioNF.Rows("3:" & Rows.Count).Select
                
                With Selection.Interior
                    .Pattern = xlNone
                    .TintAndShade = 0
                    .PatternTintAndShade = 0
                End With
            
            RelatórioNF.AutoFilterMode = False
            
        End If
        
Range("A2").Select

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

RelatórioNF.Activate

RelatórioNF.Rows("3:" & Rows.Count).ClearContents

RelatórioNF.Rows("3:" & Rows.Count).Select
    
    With Selection.Interior
        .Pattern = xlNone
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    
RelatórioNF.AutoFilterMode = False

RelatórioNF.Range("A2").Select

Call Bloquear
Call ReativarElementos

End Sub


