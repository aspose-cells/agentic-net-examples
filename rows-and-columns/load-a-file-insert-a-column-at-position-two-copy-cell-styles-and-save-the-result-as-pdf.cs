// Title: Insert a column at position 2, copy its formatting, and save the worksheet as PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells insert column B and copy formatting from column A | How to copy column styles after inserting a new column using Aspose.Cells | Export modified Excel worksheet to PDF with Aspose.Cells C# example | Aspose.Cells insert column and preserve cell style before PDF conversion | Save workbook as PDF after column insertion using PdfSaveOptions in C#
// Tags: add new column Aspose.Cells C# | copy column formatting Aspose.Cells | PdfSaveOptions configuration Aspose.Cells | export worksheet to PDF Aspose.Cells | maintain formatting after column insertion

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsColumnInsertPdf
{
    // The example loads an Excel file, inserts a new column at index 1 (column B) in the first worksheet, copies the style from the adjacent left column to each cell in the inserted column, and then saves the updated workbook as a PDF using PdfSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input file path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPdfPath = "output.pdf";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Work with the first worksheet (you can change the index as needed)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Insert a new column at position 2 (zero‑based index 1)
                int insertIndex = 1; // Column B
                cells.InsertColumn(insertIndex);
                Console.WriteLine($"Inserted a new column at index {insertIndex}.");

                // Copy styles from the column to the left (index insertIndex - 1) to the new column
                int sourceColumn = insertIndex - 1;
                int maxRow = cells.MaxDataRow; // Number of rows that contain data
                // Ensure we also cover rows that may be empty but have formatting
                int totalRows = Math.Max(maxRow + 1, worksheet.Cells.Rows.Count);

                for (int row = 0; row < totalRows; row++)
                {
                    // Get style from source cell (if it exists)
                    Cell sourceCell = cells[row, sourceColumn];
                    Style sourceStyle = sourceCell.GetStyle();

                    // Apply the style to the destination cell
                    Cell destCell = cells[row, insertIndex];
                    destCell.SetStyle(sourceStyle);
                }
                Console.WriteLine("Copied cell styles from the left column to the inserted column.");

                // Save the workbook as PDF
                // You can customize PDF options if required
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false // Example option; adjust as needed
                };

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
