// Title: Insert product subtotals for column J with summary rows above each group using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add product subtotal for column J above each group | C# generate subtotal rows above groups using Aspose.Cells Subtotal method | How to use ConsolidationFunction.Product with Subtotal in Aspose.Cells | Insert subtotal rows before grouped data in Excel via Aspose.Cells .NET | Create product aggregation for column J while grouping by column A in Aspose.Cells
// Tags: product aggregation subtotal Aspose.Cells | subtotal rows above groups .NET | group by column A Aspose.Cells Subtotal | ConsolidationFunction.Product usage | CellArea definition for subtotal Aspose.Cells | Excel workbook subtotal insertion C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    // The example loads an Excel workbook, defines the data range, groups rows by column A, inserts product subtotals for column J with the summary rows placed above each group, and saves the result as a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = Path.Combine(Environment.CurrentDirectory, "InputData.xlsx");
            string outputPath = Path.Combine(Environment.CurrentDirectory, "OutputWithSubtotal.xlsx");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Determine the data range (including header row)
                int firstRow = 0; // header row index
                int lastRow = sheet.Cells.MaxDataRow;
                int firstCol = 0;
                int lastCol = sheet.Cells.MaxDataColumn;

                // Define the area for subtotal operation
                CellArea area = new CellArea
                {
                    StartRow = firstRow,
                    StartColumn = firstCol,
                    EndRow = lastRow,
                    EndColumn = lastCol
                };

                // Group by column A (index 0) and apply Product on column J (index 9)
                int groupByColumnIndex = 0;
                int[] subtotalColumns = new int[] { 9 }; // column J

                // Create subtotal rows placed above each group (isSummaryBelow = false)
                // replace = false (do not replace existing subtotals), pageBreaks = false
                sheet.Cells.Subtotal(area, groupByColumnIndex, ConsolidationFunction.Product, subtotalColumns, false, false, false);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Subtotal added successfully. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
