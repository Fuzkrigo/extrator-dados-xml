Attribute VB_Name = "LimparComplemet"
Option Explicit

Public Sub Apagar_dadosCOMPLEMENT()

Dim Result As VbMsgBoxResult

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatórioComplementar.Activate
    
    Result = MsgBox("Tem certeza que deseja limpar  todos os dados?" & vbCrLf & _
                    "Essa ação não pode ser desfeita.", vbExclamation + vbYesNo, "Limpar Dados?")
                    
        If Result = vbYes Then
        
            RelatórioComplementar.ShowAllData
            
            RelatórioComplementar.Rows("3:" & Rows.Count).ClearContents
            
            RelatórioComplementar.AutoFilterMode = False
        
        End If
        
Range("A2").Select

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

RelatórioComplementar.Activate

RelatórioComplementar.Rows("3:" & Rows.Count).ClearContents

RelatórioComplementar.AutoFilterMode = False

RelatórioComplementar.Range("A2").Select

Call Bloquear
Call ReativarElementos

End Sub






