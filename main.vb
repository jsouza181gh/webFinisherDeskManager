Sub fin()

Dim navegador As New EdgeDriver
Dim w As Worksheet
Dim nRows As Long

Set w = Sheets("Chamados")
nRows = w.Cells(w.Rows.Count, 1).End(xlUp).Row

navegador.Get ("https://kbi.desk.ms/?LoginTicket")
navegador.Window.Maximize
navegador.FindElementByXPath("//*[@id='ModalLoginTicket']/div/div/div[2]/form/div[1]/input").SendKeys ("usuario")
navegador.FindElementByXPath("//*[@id='ModalLoginTicket']/div/div/div[2]/form/div[2]/input").SendKeys ("senha")
navegador.FindElementByXPath("//*[@id='ModalLoginTicket']/div/div/div[2]/form/div[4]/button").Click
navegador.FindElementByXPath("//*[@id='side-menu']/li[3]/ul/li[1]/a").Click
navegador.FindElementByXPath("//*[@id='prop-type-group']/div[1]/label[5]").Click

For i = 2 To nRows
    On Error Resume Next
    navegador.FindElementByXPath("//*[@id='PanelChamadosSuporte']/div[2]/div[2]/div/div[1]/div/div/div/div/button[1]").Click
    Application.Wait (Now + TimeValue("0:00:01"))
    navegador.FindElementByXPath("//*[@id='PanelChamadosSuporte']/div[2]/div[2]/div/div[1]/div/div/div/input").SendKeys (w.Range("A" & i).Value)
    Do While navegador.FindElementByXPath("//*[@id='PanelChamadosSuporte']/div[2]/div[2]/div/div[2]/table/tbody/tr/td[1]").Text <> w.Range("A" & i).Value
        Application.Wait (Now + TimeValue("0:00:01"))
    Loop
    statusChamado = navegador.FindElementByXPath("//*[@id='PanelChamadosSuporte']/div[2]/div[2]/div/div[2]/table/tbody/tr/td[9]/img").Attribute("data-original-title")
    If Not statusChamado = "Aguardando Aprovação" Then
        If Not statusChamado = "Finalizado" Then
            navegador.FindElementByXPath("//*[@id='PanelChamadosSuporte']/div[2]/div[2]/div/div[2]/table/tbody/tr").Click
            navegador.FindElementByXPath("//*[@id='Aba1ChamadosSuporte']/form[2]/ul/li[1]/div[4]/div[1]/div[2]/div[1]/span[2]/span[1]/span/span[2]").Click
            navegador.FindElementByXPath("//*[@id='Aba1ChamadosSuporte']/form[2]/ul/li[1]/div[4]/div[1]/div[3]/div[1]/span[2]/span[1]/span/span[2]").Click
            navegador.FindElementByXPath("/html/body/span/span/span[1]/input").SendKeys ("Finalizado")
            Application.Wait (Now + TimeValue("0:00:03"))
            navegador.FindElementByXPath("/html/body/span/span/span[2]").Click
            navegador.FindElementByXPath("//*[@id='Aba1ChamadosSuporte']/form[2]/ul/li[1]/div[4]/div[1]/div[10]/div/textarea").SendKeys (w.Cells(i, 2).Value)
            navegador.FindElementByXPath("//*[@id='Aba1ChamadosSuporte']/form[2]/ul/li[1]/div[4]/div[1]/div[11]/div/textarea").SendKeys (w.Cells(i, 2).Value)
            Application.Wait (Now + TimeValue("0:00:01"))
            navegador.FindElementByXPath("//*[@id='Aba1ChamadosSuporte']/form[2]/ul/li[1]/div[1]").Click
            navegador.FindElementByXPath("//*[@id='ModalChamadosSuporte']/div/div/div[1]/button/span").Click
            iter = 0
            Do While statusChamado <> "Finalizado"
                If iter = 50 Then GoTo proximo
                Application.Wait (Now + TimeValue("0:00:01"))
                statusChamado = navegador.FindElementByXPath("//*[@id='PanelChamadosSuporte']/div[2]/div[2]/div/div[2]/table/tbody/tr/td[9]/img").Attribute("data-original-title")
                iter = iter + 1
            Loop
            w.Cells(i, 3).Value = statusChamado
        End If
    Else
        w.Cells(i, 3).Value = statusChamado
    End If
proximo:
Next

End Sub