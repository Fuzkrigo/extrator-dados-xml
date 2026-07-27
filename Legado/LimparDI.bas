Attribute VB_Name = "LimparDI"
Option Explicit

Public Sub Apagar_dadosDI()

Dim Result As VbMsgBoxResult

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatórioD.Activate
    
    Result = MsgBox("Tem certeza que deseja limpar  todos os dados?" & vbCrLf & _
                    "Essa ação não pode ser desfeita.", vbExclamation + vbYesNo, "Limpar Dados?")
                    
        If Result = vbYes Then
        
            RelatórioD.ShowAllData
            
            RelatórioD.Rows("3:" & Rows.Count).ClearContents
            
            RelatórioD.AutoFilterMode = False
        
        End If
        
Range("A2").Select

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

RelatórioD.Activate

RelatórioD.Rows("3:" & Rows.Count).ClearContents

RelatórioD.AutoFilterMode = False

RelatórioD.Range("A2").Select

Call Bloquear
Call ReativarElementos

End Sub


