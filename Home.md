Sub CreateChart()

'Create a new presentation
 Dim pres As Presentation
 Set pres = Application.Presentations.Add

'Add a new slide
 Dim slide As Slide
 Set slide = pres.Slides.Add(1, ppLayoutText)

'Add a chart to the slide
 Dim chart As Chart
 Set chart = slide.Shapes.AddChart.Chart

'Set chart data
 Dim data As ChartData
 Set data = chart.ChartData
 data.Activate

'Add data to the chart
 Dim ws As Worksheet
 Set ws = data.Workbook.Worksheets(1)
 ws.Cells(1, 1).Value = "Product"
 ws.Cells(1, 2).Value = "Sales"
 ws.Cells(2, 1).Value = "Widget A"
 ws.Cells(2, 2).Value = 1000
 ws.Cells(3, 1).Value = "Widget B"
 ws.Cells(3, 2).Value = 2000
 ws.Cells(4, 1).Value = "Widget C"
 ws.Cells(4, 2).Value = 3000

'Update the chart
 chart.SetSourceData Source:=ws.Range("A1:B4")
 chart.ChartType = xlColumnClustered

End Sub

