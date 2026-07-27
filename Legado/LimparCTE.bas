Attribute VB_Name = "LimparCTE"
Option Explicit

Public Sub Apagar_dadosCTE()

Dim Result As VbMsgBoxResult

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatórioCTE.Activate
    
    Result = MsgBox("Tem certeza que deseja limpar  todos os dados?" & vbCrLf & _
                    "Essa ação não pode ser desfeita.", vbExclamation + vbYesNo, "Limpar Dados?")
                    
        If Result = vbYes Then
        
            RelatórioCTE.ShowAllData
            
            RelatórioCTE.Rows("3:" & Rows.Count).ClearContents
            
            RelatórioCTE.AutoFilterMode = False
        
        End If
        
Range("A2").Select

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

RelatórioCTE.Activate

RelatórioCTE.Rows("3:" & Rows.Count).ClearContents

RelatórioCTE.AutoFilterMode = False

RelatórioCTE.Range("A2").Select

Call Bloquear
Call ReativarElementos

End Sub




