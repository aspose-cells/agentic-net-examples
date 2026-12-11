// Title: Copy a chart sheet with its controls and formatting to another sheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy chart sheet including form controls | How to duplicate a chart sheet while keeping its formatting in Aspose.Cells | Clone chart sheet with attached checkboxes using Aspose.Cells .NET | Worksheet.AddCopy example for chart sheet in C# Aspose.Cells | Copy chart sheet to new workbook preserving chart and controls
// Tags: chart sheet cloning Aspose.Cells .NET | preserve form controls during chart sheet copy | Aspose.Cells Worksheet.AddCopy chart example | chart sheet copy preserving formatting | C# copy chart sheet with checkboxes

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartCopyDemo
{
    // The sample creates a workbook, adds a data worksheet, builds a column chart on a dedicated chart sheet, places a checkbox form control on that sheet, and then uses Worksheets.AddCopy to duplicate the entire chart sheet—including the chart, its formatting, and the checkbox—into a new sheet. It verifies the copied elements and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a data worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data for the chart.
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Value");
                dataSheet.Cells["A2"].PutValue("Apple");
                dataSheet.Cells["A3"].PutValue("Banana");
                dataSheet.Cells["A4"].PutValue("Cherry");
                dataSheet.Cells["B2"].PutValue(30);
                dataSheet.Cells["B3"].PutValue(45);
                dataSheet.Cells["B4"].PutValue(25);

                // -----------------------------------------------------------------
                // 2. Add a chart sheet (a worksheet that contains only a chart).
                // -----------------------------------------------------------------
                // Add a new worksheet that will host the chart.
                Worksheet sourceChartSheet = workbook.Worksheets.Add("SourceChartSheet");

                // Add a column chart to the worksheet.
                int chartIndex = sourceChartSheet.Charts.Add(ChartType.Column, 0, 0, 15, 10);
                Chart sourceChart = sourceChartSheet.Charts[chartIndex];

                // Set the data range for the chart (referencing the data sheet).
                sourceChart.SetChartDataRange("Data!A1:B4", true);
                sourceChart.Title.Text = "Fruit Sales";
                sourceChart.ShowLegend = true;

                // -----------------------------------------------------------------
                // 3. Add a form control (CheckBox) to the chart sheet to demonstrate
                //    that controls are also copied.
                // -----------------------------------------------------------------
                // Add a checkbox (parameters: topRow, leftColumn, height, width).
                int checkBoxIndex = sourceChartSheet.CheckBoxes.Add(2, 2, 3, 4);
                CheckBox checkBox = sourceChartSheet.CheckBoxes[checkBoxIndex];
                checkBox.Name = "ShowValues";
                checkBox.Text = "Show Values";

                // -----------------------------------------------------------------
                // 4. Copy the entire chart sheet (including the chart, its formatting,
                //    and attached controls) to a new chart sheet.
                // -----------------------------------------------------------------
                int copiedSheetIndex = workbook.Worksheets.AddCopy(sourceChartSheet.Index);
                Worksheet copiedChartSheet = workbook.Worksheets[copiedSheetIndex];
                copiedChartSheet.Name = "CopiedChartSheet";

                // -----------------------------------------------------------------
                // 5. Verify that the copied sheet contains the chart and the control.
                // -----------------------------------------------------------------
                Console.WriteLine("Source chart sheet name: " + sourceChartSheet.Name);
                Console.WriteLine("Copied chart sheet name: " + copiedChartSheet.Name);
                Console.WriteLine("Source chart count: " + sourceChartSheet.Charts.Count);
                Console.WriteLine("Copied chart count: " + copiedChartSheet.Charts.Count);
                Console.WriteLine("Source checkbox count: " + sourceChartSheet.CheckBoxes.Count);
                Console.WriteLine("Copied checkbox count: " + copiedChartSheet.CheckBoxes.Count);

                // -----------------------------------------------------------------
                // 6. Save the workbook to a file.
                // -----------------------------------------------------------------
                string outputPath = "ChartCopyResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("Stack Trace: " + ex.StackTrace);
            }
        }
    }
}
