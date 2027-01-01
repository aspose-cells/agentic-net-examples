using System;
using Aspose.Cells;

namespace AddHyperlinkExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Get the first worksheet in the workbook
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the target cell (H5). Row and column indexes are zero‑based.
                int targetRow = 4;   // Row 5 (0‑based)
                int targetColumn = 7; // Column H (0‑based)

                // Optional: put some visible text into the cell
                worksheet.Cells[targetRow, targetColumn].PutValue("Open Aspose Website");

                // Add a hyperlink that points to an external website.
                // Hyperlinks.Add(firstRow, firstColumn, totalRows, totalColumns, url)
                // For a single cell, firstRow == totalRows and firstColumn == totalColumns.
                string url = "https://www.aspose.com";
                worksheet.Hyperlinks.Add(targetRow, targetColumn, targetRow, targetColumn, url);

                // Save the workbook to a file
                string outputPath = "HyperlinkDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Cell H5 now contains a hyperlink to: {url}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – do not hide failures.
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}