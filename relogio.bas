Attribute VB_Name = "relogio"
Sub Relogio()

    'Recalcula a planilha toda hora, pra pegar a hora atualizada
    Application.CalculateFull
    
    'Chama a propria função a cada segundo
    Application.OnTime Now() + TimeValue("00:00:01"), "Relogio"
    
    'Descomentar caso queira pegar a hora do sistema
    'horaAtual = Time
    'Pega a hora da planilha
    horaAtual = CStr(Worksheets("RELOGIO VBA").Range("B35").Value)
    
    'Extrai a hora, o minuto e o segundo
    h = Hour(horaAtual)
    m = Minute(horaAtual)
    s = Second(horaAtual)
    
    'Monta novamente a hora completa,pq quando le da planilha, estava trazendo em formato errado
    horaAtual = TimeSerial(h, m, s)
    
    'Calculo do quanto de grau vai virar cada imagem
    
    'o circulo tem 360 graus, de 12 ou 00 ate 3 são 90graus, e a cada numero sao 30 graus,ou seja 30/5=6graus a cada iteracao
    
    'Minuto, a cada minuto,a imagem precisa rodar 6 graus
    Minuto = Minute(horaAtual) * 6
    'Segundo, a cada segundo a imagem precisa rodar 6 graus
    Segundo = Second(horaAtual) * 6
    'Hora é o mais complexo, pois ele precisa ir mudando um pouco a cada minuto que rodando, então ele quebra a quantidade de minutos em 12( que éa quantidade de valores de 30 graus, e soma o valor da hora multiplicado 30 para dar a posição intermediaria)
    Hora = (Hour(horaAtual) * 30) + (Minuto / 12)


    'Identifica para o algoritmo quais são cada ponteiro
    Set ponteiroHora = Worksheets("RELOGIO VBA").Shapes("ponHora")
    Set ponteiroMinuto = Worksheets("RELOGIO VBA").Shapes("ponMinuto")
    Set ponteiroSegundo = Worksheets("RELOGIO VBA").Shapes("ponSegundo")
    
    'Realiza a rotação da imagem
    ponteiroHora.Rotation = Hora
    ponteiroMinuto.Rotation = Minuto
    ponteiroSegundo.Rotation = Segundo
    
End Sub



