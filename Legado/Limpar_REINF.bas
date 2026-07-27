Attribute VB_Name = "Limpar_REINF"
Option Explicit

Public Sub Apagar_dadosPF()

Dim Result As VbMsgBoxResult

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatorioPF.Activate
    
    Result = MsgBox("Tem certeza que deseja limpar  todos os dados?" & vbCrLf & _
                    "Essa ação não pode ser desfeita.", vbExclamation + vbYesNo, "Limpar Dados?")
                    
        If Result = vbYes Then
        
            RelatorioPF.ShowAllData
            
            RelatorioPF.Rows("3:" & Rows.Count).ClearContents
            
            RelatorioPF.Rows("3:" & Rows.Count).Select
                
                With Selection.Interior
                    .Pattern = xlNone
                    .TintAndShade = 0
                    .PatternTintAndShade = 0
                End With
            
            RelatorioPF.AutoFilterMode = False
            
        End If
        
Range("A2").Select

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

RelatorioPF.Activate

RelatorioPF.Rows("3:" & Rows.Count).ClearContents

RelatorioPF.Rows("3:" & Rows.Count).Select
    
    With Selection.Interior
        .Pattern = xlNone
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    
RelatorioPF.AutoFilterMode = False

RelatorioPF.Range("A2").Select

Call Bloquear
Call ReativarElementos

End Sub

Public Sub Apagar_dadosPJ()

Dim Result As VbMsgBoxResult

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatorioPJ.Activate
    
    Result = MsgBox("Tem certeza que deseja limpar  todos os dados?" & vbCrLf & _
                    "Essa ação não pode ser desfeita.", vbExclamation + vbYesNo, "Limpar Dados?")
                    
        If Result = vbYes Then
        
            RelatorioPJ.ShowAllData
            
            RelatorioPJ.Rows("3:" & Rows.Count).ClearContents
            
            RelatorioPJ.Rows("3:" & Rows.Count).Select
                
                With Selection.Interior
                    .Pattern = xlNone
                    .TintAndShade = 0
                    .PatternTintAndShade = 0
                End With
            
            RelatorioPJ.AutoFilterMode = False
            
        End If
        
Range("A2").Select

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

RelatorioPJ.Activate

RelatorioPJ.Rows("3:" & Rows.Count).ClearContents

RelatorioPJ.Rows("3:" & Rows.Count).Select
    
    With Selection.Interior
        .Pattern = xlNone
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    
RelatorioPJ.AutoFilterMode = False

RelatorioPJ.Range("A2").Select

Call Bloquear
Call ReativarElementos

End Sub

