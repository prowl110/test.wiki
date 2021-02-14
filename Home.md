Welcome to the test wiki!
Sub aAA()
 Dim co As ChartObject
    Dim Name As Variant
    Dim kokugo As Variant
    Dim sugaku As Variant
    Dim eigo As Variant
   
    Dim a
    a = 25 / 24
    kokugo_x = Array(a, a, a)
        sugaku_x = Array(a, a, a)
            eigo_x = Array(a, a, a)
   
    kokugo = Array(80, 70, 90)
   
    sugaku = Array(65, 78, 50)
   
    eigo = Array(55, 90, 80)
   
    Set co = ActiveSheet.ChartObjects.Add(10, 10, 300, 200)
   
       'グラフ形式を設定
    With co.Chart
        .ChartType = xlXYScatter
        With .Axes(xlCategory)
            .CategoryType = xlCategoryScale
            .MinimumScale = 18 / 24
            .MaximumScale = 34 / 24
            .MajorUnit = 1 / 24
            .MinorUnit = 1 / 24
            .TickLabels.NumberFormatLocal = "hh"
            
        End With
        With .Axes(xlValue)
            .MinimumScale = 40
            .MaximumScale = 200
            .MajorUnit = 20
            .MinorUnit = 20

        End With
    End With



    '凡例非表示
    co.Chart.HasLegend = True
   
    With co.Chart.SeriesCollection.NewSeries

        .Name = "朝・晩収縮期"
        .Values = kokugo  '１軸目の値
        .XValues = kokugo_x
    End With
    '二軸目の値
    With co.Chart.SeriesCollection.NewSeries
    
        .Name = "数学"
       
        .Values = sugaku
        
        .XValues = sugaku_x
   
    End With
   
    '三軸目の値
    With co.Chart.SeriesCollection.NewSeries
       
        .Name = "英語"
       
        .Values = eigo
        
        .XValues = eigo_x
    End With
End Sub
