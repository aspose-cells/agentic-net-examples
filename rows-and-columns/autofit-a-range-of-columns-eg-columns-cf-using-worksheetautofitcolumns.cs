// Title: How to auto‑fit columns C‑F in an Excel worksheet using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells auto fit columns C to F only | Worksheet.AutoFitColumns method example for a specific column range | Adjust column width for columns C through F with Aspose.Cells | Auto‑size multiple columns in an Excel file using Aspose.Cells C# | Get column width after auto‑fit in Aspose.Cells C#
// Tags: Aspose.Cells auto-fit specific column range | Worksheet.AutoFitColumns C# example | auto-size Excel columns C-F Aspose.Cells | retrieve column width after autofit Aspose.Cells | save workbook after column autofit Aspose.Cells

using System;
using Aspose.Cells;

namespace AutoFitColumnsDemo
{
    // The example creates a workbook, fills columns C‑F with text, numbers and dates, calls Worksheet.AutoFitColumns(2,5) to auto‑size those columns, prints the resulting widths, and saves the file as AutoFitColumns_C_F.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data in columns C‑F (zero‑based indexes 2‑5)
                sheet.Cells["C1"].PutValue("Short");
                sheet.Cells["D1"].PutValue("A bit longer text");
                sheet.Cells["E1"].PutValue("This is a considerably longer piece of text that should cause the column to expand");
                sheet.Cells["F1"].PutValue("Medium length");

                // Add additional rows to demonstrate the effect
                sheet.Cells["C2"].PutValue("Another short");
                sheet.Cells["D2"].PutValue("Another longer text that will affect column width");
                sheet.Cells["E2"].PutValue(1234567890);
                sheet.Cells["F2"].PutValue(DateTime.Now);

                // Auto‑fit columns C through F (indexes 2 to 5)
                sheet.AutoFitColumns(2, 5);

                // Display the resulting column widths
                for (int col = 2; col <= 5; col++)
                {
                    double width = sheet.Cells.GetColumnWidth(col);
                    Console.WriteLine($"Column {(char)('A' + col)} width after autofit: {width}");
                }

                // Save the workbook
                string outputFile = "AutoFitColumns_C_F.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputFile}\"");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
