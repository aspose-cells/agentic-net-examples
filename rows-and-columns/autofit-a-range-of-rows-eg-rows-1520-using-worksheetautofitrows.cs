// Title: Auto‑fit rows 15‑20 in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# example to auto‑fit rows 15 to 20 in an XLSX file | how to use Worksheet.AutoFitRows for a specific row range in .NET | C# code to adjust row height of wrapped text rows with Aspose.Cells
// Tags: Worksheet.AutoFitRows method usage | auto‑fit row height Aspose.Cells XLSX | apply text wrap style before auto‑fit rows C# | adjust Excel row heights for a range using Aspose.Cells | auto‑fit rows in .NET with Worksheet.AutoFitRows

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a workbook, fills rows 15‑20 with long and multiline wrapped text, enables text wrapping on the cells, calls Worksheet.AutoFitRows(14, 19) to automatically adjust the heights of those rows, auto‑fits all columns, and saves the file as AutoFitRows_15_20.xlsx on the desktop.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate rows 15‑20 (zero‑based indices 14‑19) with sample data
            for (int row = 14; row <= 19; row++)
            {
                // Column A: long text that will require row height adjustment
                string longText = $"This is a very long text for row {row + 1} that should cause the row height to increase when auto‑fitted.";
                sheet.Cells[row, 0].PutValue(longText);
                Style styleA = sheet.Cells[row, 0].GetStyle();
                styleA.IsTextWrapped = true;
                sheet.Cells[row, 0].SetStyle(styleA);

                // Column B: multiline text with explicit line breaks
                string multiLine = $"Line1{Environment.NewLine}Line2{Environment.NewLine}Line3 for row {row + 1}";
                sheet.Cells[row, 1].PutValue(multiLine);
                Style styleB = sheet.Cells[row, 1].GetStyle();
                styleB.IsTextWrapped = true;
                sheet.Cells[row, 1].SetStyle(styleB);
            }

            // Auto‑fit rows 15‑20 (indices 14‑19)
            sheet.AutoFitRows(14, 19);

            // Auto‑fit columns for better visibility
            sheet.AutoFitColumns();

            // Save the workbook to the user's Desktop
            string desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            string outputFile = Path.Combine(desktopPath, "AutoFitRows_15_20.xlsx");
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
