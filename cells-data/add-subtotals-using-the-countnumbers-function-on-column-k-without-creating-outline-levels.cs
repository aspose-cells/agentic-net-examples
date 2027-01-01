// Title: Add a Count subtotal to column K in an Excel file with Aspose.Cells for .NET without creating outline levels
// Common Searches: Aspose.Cells C# subtotal column K count function without outline | How to use cells.Subtotal to add numeric totals in Excel using .NET | Add subtotal to specific column in Excel workbook using Aspose.Cells Subtotal method | C# code to add count subtotals to column K without grouping in Aspose.Cells | Create Excel subtotal on column K with Count aggregation in Aspose.Cells for .NET
// Tags: cells.Subtotal count aggregation .NET | add subtotal to column K Aspose.Cells | disable outline levels subtotal Aspose | numeric count subtotal Excel .NET | subtotal without grouping Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AddSubtotalExample
{
    // The example creates or loads an Excel workbook, defines the used range, and uses the cells.Subtotal method with the Count function on column K. Outline levels, page breaks, and replacement of existing data are disabled, resulting in a simple numeric count subtotal placed directly in column K, and the workbook is saved as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists; create a simple workbook if it does not.
                if (!File.Exists(inputPath))
                {
                    Workbook tempWb = new Workbook();
                    Worksheet tempWs = tempWb.Worksheets[0];
                    Cells tempCells = tempWs.Cells;

                    // Add header in column K (index 10) and some numeric data.
                    tempCells[0, 10].PutValue("Amount");
                    for (int i = 1; i <= 5; i++)
                    {
                        tempCells[i, 10].PutValue(i * 10); // Sample numbers: 10,20,...
                    }

                    tempWb.Save(inputPath);
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the used range.
                int maxRow = cells.MaxDataRow;          // zero‑based index of the last row with data
                int maxColumn = cells.MaxDataColumn;    // zero‑based index of the last column with data

                // Define the data area (from first cell to the last used cell).
                CellArea dataArea = new CellArea
                {
                    StartRow = 0,
                    StartColumn = 0,
                    EndRow = maxRow,
                    EndColumn = maxColumn
                };

                // Column K is the 11th column (zero‑based index = 10).
                int columnKIndex = 10;

                // Use the Count function (counts numeric cells).
                ConsolidationFunction function = ConsolidationFunction.Count;

                // Subtotal will be placed in column K itself.
                int[] subtotalColumns = new int[] { columnKIndex };

                // Add subtotals:
                //   isOutline = false  -> no outline levels,
                //   pageBreaks = false -> no page breaks,
                //   replaceExisting = false -> keep existing data unchanged.
                cells.Subtotal(dataArea, columnKIndex, function, subtotalColumns, false, false, false);

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Subtotal added using Count on column K. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
