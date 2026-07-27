Attribute VB_Name = "LimparFiltro"
Option Explicit
Sub LimparFiltros_NFE()
Attribute LimparFiltros_NFE.VB_ProcData.VB_Invoke_Func = " \n14"

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatórioNF.Activate
    
    RelatórioNF.ShowAllData
    
    ActiveWindow.SmallScroll Down:=-10000

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

Call Bloquear
Call ReativarElementos

Exit Sub

End Sub

Sub LimparFiltros_DI()

Call DesativarElementos
Call Desbloquear

On Error GoTo erro
    
    RelatórioD.Activate
    
    RelatórioD.ShowAllData
    
    ActiveWindow.SmallScroll Down:=-10000

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

Call Bloquear
Call ReativarElementos

Exit Sub

End Sub

Sub LimparFiltros_CTE()

Call DesativarElementos
Call Desbloquear

On Error GoTo erro

    RelatórioCTE.Activate
    
    RelatórioCTE.ShowAllData
    
    ActiveWindow.SmallScroll Down:=-10000

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

Call Bloquear
Call ReativarElementos

Exit Sub

End Sub

Sub LimparFiltros_CTE_COMPLEMENT()

Call DesativarElementos
Call Desbloquear

On Error GoTo erro

    RelatórioComplementar.Activate
    
    RelatórioComplementar.ShowAllData
    
    ActiveWindow.SmallScroll Down:=-10000

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

Call Bloquear
Call ReativarElementos

Exit Sub

End Sub

Sub Filtrar_Rateio()

Call DesativarElementos
Call Desbloquear
    
    RelatórioNF.Activate

    RelatórioNF.Range("A2:BI" & Rows.Count).AutoFilter Field:=61, Criteria1:="SIM", Operator:=xlAnd
    
    ActiveWindow.SmallScroll Down:=-10000
    
Call Bloquear
Call ReativarElementos

End Sub

Sub LimparFiltros_PF()

Call DesativarElementos
Call Desbloquear

On Error GoTo erro

    RelatorioPF.Activate
    
    RelatorioPF.ShowAllData
    
    ActiveWindow.SmallScroll Down:=-10000

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

Call Bloquear
Call ReativarElementos

Exit Sub

End Sub

Sub LimparFiltros_PJ()

Call DesativarElementos
Call Desbloquear

On Error GoTo erro

    RelatorioPJ.Activate
    
    RelatorioPJ.ShowAllData
    
    ActiveWindow.SmallScroll Down:=-10000

Call Bloquear
Call ReativarElementos

Exit Sub

erro:

Call Bloquear
Call ReativarElementos

Exit Sub

End Sub
