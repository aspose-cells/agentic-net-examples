// Title: Calculate average subtotal for column F and insert summary rows at the top of an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add average subtotal for column F with summary rows on top | How to use Worksheet.Cells.Subtotal to place subtotal rows above data in Excel | Aspose.Cells example grouping by first column and calculating average of column F | Insert subtotal rows at the beginning of a worksheet using Aspose.Cells for .NET | Aspose.Cells Subtotal method parameters isSummaryBelow false C# example | Calculate column F average and add top summary rows in an Excel file with Aspose.Cells | Define CellArea for full data range and apply average subtotal in Aspose.Cells
// Tags: average subtotal column F Aspose.Cells | summary rows above data Aspose.Cells | Worksheet.Cells.Subtotal API C# | group by first column subtotal Aspose.Cells | CellArea range definition Aspose.Cells | isSummaryBelow false parameter Aspose.Cells | Excel workbook subtotal insertion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    // The C# program loads an existing Excel workbook, creates a CellArea covering the entire data range, and uses Worksheet.Cells.Subtotal with ConsolidationFunction.Average to compute the average of column F grouped by the first column. The summary rows are inserted above the data (isSummaryBelow = false) and the modified workbook is saved.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output Excel files.
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Determine data range.
                int headerRowIndex = 0;                                   // Header row (zero‑based).
                int lastDataRowIndex = sheet.Cells.MaxDataRow;            // Last row with data.
                int lastDataColumnIndex = sheet.Cells.MaxDataColumn;      // Last column with data.

                // Column F (zero‑based index = 5).
                int columnFIndex = 5;

                // Create a CellArea covering the entire data range (including header).
                CellArea area = CellArea.CreateCellArea(headerRowIndex, 0, lastDataRowIndex, lastDataColumnIndex);

                // Add subtotal (average) for column F, grouped by the first column (index 0).
                // Summary rows are placed above the data (isSummaryBelow = false).
                // Replace existing subtotals (replace = true) and do not insert page breaks (pageBreaks = false).
                sheet.Cells.Subtotal(area, 0, ConsolidationFunction.Average, new int[] { columnFIndex }, false, true, false);

                // Save the workbook with the subtotal row.
                workbook.Save(outputPath);

                Console.WriteLine($"Subtotal (average of column F) added successfully. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
