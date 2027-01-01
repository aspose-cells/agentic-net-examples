using System;
using Aspose.Cells;

namespace EnableGridlinesPrinting
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with 5 worksheets for demonstration.
                Workbook workbook = new Workbook();
                // Ensure we have at least 5 worksheets.
                while (workbook.Worksheets.Count < 5)
                {
                    workbook.Worksheets.Add();
                }

                // Populate each worksheet with some sample data.
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    ws.Name = $"Sheet{i + 1}";
                    ws.Cells["A1"].PutValue($"Data in {ws.Name}");
                    ws.Cells["B2"].PutValue(i + 1);
                }

                // Enable printing of gridlines only for the first three worksheets.
                int sheetsToEnable = Math.Min(3, workbook.Worksheets.Count);
                for (int i = 0; i < sheetsToEnable; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    // The PrintGridlines property belongs to the PageSetup of the worksheet.
                    ws.PageSetup.PrintGridlines = true;
                }

                // Save the workbook to a file.
                string outputPath = "GridlinesPrintingDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Gridlines will be printed for the first three worksheets only.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}