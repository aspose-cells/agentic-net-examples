// Title: How to auto‑fit a block of rows (rows 2‑5) using Worksheet.AutoFitRows(startRow, endRow) in Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells auto fit rows 2 to 5 example | Worksheet.AutoFitRows overload with startRow and endRow usage | adjust row height for a range of rows in Excel using Aspose.Cells .NET | auto‑fit specific rows in a workbook with Aspose.Cells C# code | programmatically autofit rows block in Aspose.Cells
// Tags: Worksheet.AutoFitRows range overload | auto fit specific rows Aspose.Cells | C# Excel row height adjustment | Aspose.Cells block row autofit | Excel row autofit range .NET

using System;
using System.Drawing;
using Aspose.Cells;

namespace AutoFitRowsDemo
{
    // Demonstrates creating a workbook, populating rows with single‑line and multi‑line text, displaying pixel heights of rows 2‑5 before and after calling sheet.AutoFitRows(2,5), and saving the workbook as AutoFitRowsBlockDemo.xlsx on the desktop.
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
                Cells cells = sheet.Cells;

                // Populate rows 0 through 8 with sample data
                for (int i = 0; i <= 8; i++)
                {
                    // Put a different length string in column A
                    cells[i, 0].PutValue($"Row {i} - This is a sample text that may be quite long for demonstration purposes.");

                    // Add a multi‑line string in column B for even rows
                    if (i % 2 == 0)
                    {
                        cells[i, 1].PutValue($"Line1 of row {i}\nLine2 of row {i}\nLine3 of row {i}");
                    }

                    // Apply a border style to even rows to show that styling does not affect AutoFitRows
                    if (i % 2 == 0)
                    {
                        Style style = cells[i, 0].GetStyle();
                        style.SetBorder(BorderType.BottomBorder, CellBorderType.Thin, Color.Black);
                        cells[i, 0].SetStyle(style);
                        cells[i, 1].SetStyle(style);
                    }
                }

                // Display row heights before autofit for rows 2 through 5
                Console.WriteLine("Row heights before AutoFitRows (rows 2‑5):");
                for (int i = 2; i <= 5; i++)
                {
                    Console.WriteLine($"Row {i}: {cells.GetRowHeightPixel(i)} pixels");
                }

                // Auto‑fit rows 2 through 5 (zero‑based indices)
                sheet.AutoFitRows(2, 5);

                // Display row heights after autofit for rows 2 through 5
                Console.WriteLine("\nRow heights after AutoFitRows (rows 2‑5):");
                for (int i = 2; i <= 5; i++)
                {
                    Console.WriteLine($"Row {i}: {cells.GetRowHeightPixel(i)} pixels");
                }

                // Save the workbook to the user's Desktop for verification
                string desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputPath = System.IO.Path.Combine(desktopPath, "AutoFitRowsBlockDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
