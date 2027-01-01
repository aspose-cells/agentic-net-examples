// Title: How to set worksheet StandardWidth and auto‑fit selected columns with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set default column width and auto fit specific columns | C# example overriding StandardWidth using AutoFitColumns in Aspose.Cells | Retrieve column width before and after AutoFitColumns with Aspose.Cells | AutoFit a rectangular range of columns in Aspose.Cells .NET | Save workbook after adjusting column widths using Aspose.Cells C#
// Tags: worksheet default column width Aspose.Cells | auto fit specific columns Aspose.Cells | override StandardWidth using AutoFitColumns | retrieve column width in characters Aspose.Cells | auto fit rectangular column range Aspose.Cells | save workbook after column width adjustment Aspose.Cells

using System;
using Aspose.Cells;

namespace StandardWidthAutoFitDemo
{
    // Creates a workbook, sets Cells.StandardWidth to 20 characters, fills four columns with varying data lengths, prints column widths before and after calling AutoFitColumns on a single column and then on a full A‑D range, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Set the default column width (StandardWidth) for the worksheet
                // ------------------------------------------------------------
                // StandardWidth is measured in characters. Setting it to 20 characters.
                worksheet.Cells.StandardWidth = 20.0;
                Console.WriteLine($"StandardWidth set to: {worksheet.Cells.StandardWidth} characters.");

                // ------------------------------------------------------------
                // 2. Populate some data that will require wider columns
                // ------------------------------------------------------------
                // Column A (index 0) – short text
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["A3"].PutValue(2);

                // Column B (index 1) – medium length text
                worksheet.Cells["B1"].PutValue("Description");
                worksheet.Cells["B2"].PutValue("Short description");
                worksheet.Cells["B3"].PutValue("Another short description");

                // Column C (index 2) – long text that will exceed the StandardWidth
                worksheet.Cells["C1"].PutValue("LongText");
                worksheet.Cells["C2"].PutValue("This is a very long piece of text that should cause the column to expand when auto‑fit is applied.");
                worksheet.Cells["C3"].PutValue("Another extremely long text entry that will demonstrate the auto‑fit overriding the StandardWidth.");

                // Column D (index 3) – numeric values (no need to expand)
                worksheet.Cells["D1"].PutValue("Amount");
                worksheet.Cells["D2"].PutValue(12345.67);
                worksheet.Cells["D3"].PutValue(89012.34);

                // ------------------------------------------------------------
                // 3. Show column widths before AutoFit
                // ------------------------------------------------------------
                Console.WriteLine("\nColumn widths BEFORE AutoFit (in characters):");
                for (int col = 0; col <= 3; col++)
                {
                    double width = worksheet.Cells.GetColumnWidth(col);
                    Console.WriteLine($"Column {(char)('A' + col)}: {width:F2}");
                }

                // ------------------------------------------------------------
                // 4. AutoFit a specific range of columns (C only) – this should override StandardWidth for column C
                // ------------------------------------------------------------
                // AutoFitColumns(firstColumn, lastColumn) uses zero‑based column indexes.
                int firstColumnToFit = 2; // Column C
                int lastColumnToFit = 2;  // Column C only
                worksheet.AutoFitColumns(firstColumnToFit, lastColumnToFit);
                Console.WriteLine($"\nAutoFitColumns called for columns {firstColumnToFit} to {lastColumnToFit} (C).");

                // ------------------------------------------------------------
                // 5. Show column widths after AutoFit of column C
                // ------------------------------------------------------------
                Console.WriteLine("\nColumn widths AFTER AutoFit of column C:");
                for (int col = 0; col <= 3; col++)
                {
                    double width = worksheet.Cells.GetColumnWidth(col);
                    Console.WriteLine($"Column {(char)('A' + col)}: {width:F2}");
                }

                // ------------------------------------------------------------
                // 6. AutoFit a rectangle range (rows 0‑2, columns 0‑3) – this will auto‑fit all four columns
                // ------------------------------------------------------------
                worksheet.AutoFitColumns(0, 0, 2, 3);
                Console.WriteLine("\nAutoFitColumns called for rectangle rows 0‑2, columns 0‑3 (A‑D).");

                // ------------------------------------------------------------
                // 7. Show final column widths after full range AutoFit
                // ------------------------------------------------------------
                Console.WriteLine("\nColumn widths AFTER full range AutoFit:");
                for (int col = 0; col <= 3; col++)
                {
                    double width = worksheet.Cells.GetColumnWidth(col);
                    Console.WriteLine($"Column {(char)('A' + col)}: {width:F2}");
                }

                // ------------------------------------------------------------
                // 8. Save the workbook to verify the visual result
                // ------------------------------------------------------------
                string outputPath = "StandardWidthAutoFitDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
