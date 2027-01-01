// Title: Load or create a workbook, set long text in cell A1 with wrapping, and auto‑fit the row using Aspose.Cells for .NET (C#)
// Common Searches: how to auto‑fit a row after setting wrapped text in Aspose.Cells C# | Aspose.Cells .NET example for loading a workbook and adjusting row height based on cell content | C# code to write a long string to a cell and automatically increase row height with Aspose.Cells | using Aspose.Cells to create a new workbook if the file is missing and auto‑fit rows | Aspose.Cells C# auto‑fit row 0 after modifying cell A1
// Tags: row height adjustment Aspose.Cells C# | text wrapping cell Aspose.Cells | cell value update Aspose.Cells | conditional workbook load Aspose.Cells | save workbook Xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsAutoFitRowDemo
{
    // The sample loads an existing XLSX file or creates a new workbook, writes a long string to cell A1, enables text wrapping, calls AutoFitRow on the first row to adjust its height, and saves the result as output.xlsx, handling errors throughout.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names
            string inputFile = "input.xlsx";
            string outputFile = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load an existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputFile))
                {
                    Console.WriteLine($"Loading workbook from \"{inputFile}\"...");
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a new workbook.");
                    workbook = new Workbook(); // default format is Xlsx
                }

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Modify a cell value (A1) with a long text to demonstrate row auto‑fit
                const string longText = "This is a very long piece of text that should cause the row height to increase when auto‑fitted.";
                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue(longText);

                // Enable text wrapping so the row height can expand
                Style style = targetCell.GetStyle();
                style.IsTextWrapped = true;
                targetCell.SetStyle(style);

                // Auto‑fit the row that contains the modified cell (row index 0)
                Console.WriteLine("Auto‑fitting row 0...");
                worksheet.AutoFitRow(0);

                // Save the modified workbook
                Console.WriteLine($"Saving workbook to \"{outputFile}\"...");
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
