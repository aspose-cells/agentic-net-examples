using System;
using System.Drawing;
using Aspose.Cells;

namespace ConditionalFormattingAverageDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate column F (index 5) with sample numeric data (rows 0‑9)
                double[] sampleData = { 12.5, 7.8, 15.3, 9.0, 20.1, 5.4, 13.7, 8.2, 11.0, 14.6 };
                for (int i = 0; i < sampleData.Length; i++)
                {
                    cells[i, 5].PutValue(sampleData[i]); // Column F = index 5
                }

                // Define the range to which the conditional formatting will be applied (F1:F10)
                CellArea area = new CellArea
                {
                    StartRow = 0,
                    EndRow = sampleData.Length - 1,
                    StartColumn = 5,
                    EndColumn = 5
                };

                // Add a new conditional formatting collection to the worksheet
                int cfIndex = worksheet.ConditionalFormattings.Add();
                FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];
                cfCollection.AddArea(area);

                // Add an expression condition: cell value > AVERAGE($F:$F)
                int conditionIndex = cfCollection.AddCondition(FormatConditionType.Expression);
                FormatCondition condition = cfCollection[conditionIndex];

                // The formula is written as it would appear in Excel, using relative reference for the top‑left cell of the area
                condition.Formula1 = "F1>AVERAGE($F:$F)";

                // Create a style to highlight the cells (e.g., light orange background)
                Style style = workbook.CreateStyle();
                style.ForegroundColor = Color.Orange;
                style.Pattern = BackgroundType.Solid;
                condition.Style = style;

                // Save the workbook
                string outputPath = "ConditionalFormattingAverage.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying conditional formatting:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}