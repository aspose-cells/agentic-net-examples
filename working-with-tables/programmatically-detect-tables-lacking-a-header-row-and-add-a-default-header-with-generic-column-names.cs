// Title: Add default column headers to Excel tables that lack a header row using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells detect tables without header rows | how to add a missing header row to ListObject in an Excel workbook | programmatically insert generic column names into Excel tables with Aspose.Cells | enable ShowHeaderRow and resize table after adding header using Aspose.Cells | batch process worksheets to add default headers to tables lacking them in C#
// Tags: add missing table header Aspose.Cells | detect ListObject without header C# | insert generic column names Excel table Aspose.Cells | resize ListObject after header insertion Aspose.Cells | batch process worksheets Aspose.Cells tables

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject

namespace DetectAndAddTableHeaders
{
    // The example loads an Excel workbook, iterates through each worksheet and its ListObjects (Excel tables), checks the ShowHeaderRow property, inserts a new top row when a header is missing, fills the row with generic names (Column1, Column2, …), enables the header display, resizes the table to include the new row, and saves the updated workbook.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the input Excel file (required).
        /// args[1] – path to the output Excel file (optional, defaults to "output.xlsx" in the same folder).
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: DetectAndAddTableHeaders <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, "output.xlsx");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // ListObjects represent Excel tables
                    foreach (ListObject table in sheet.ListObjects)
                    {
                        try
                        {
                            // If the table does not display a header row, add one
                            if (!table.ShowHeaderRow)
                            {
                                Console.WriteLine($"Table \"{table.DisplayName}\" in sheet \"{sheet.Name}\" lacks a header. Adding default header.");

                                // Determine the current data range of the table
                                int firstRow = table.DataRange.FirstRow;      // zero‑based index
                                int firstCol = table.DataRange.FirstColumn;
                                int columnCount = table.DataRange.ColumnCount;

                                // Insert a new row at the top of the table to become the header row
                                sheet.Cells.InsertRows(firstRow, 1);

                                // Populate the new header row with generic names
                                for (int c = 0; c < columnCount; c++)
                                {
                                    string headerName = $"Column{c + 1}";
                                    sheet.Cells[firstRow, firstCol + c].PutValue(headerName);
                                }

                                // Enable the header display for the table
                                table.ShowHeaderRow = true;

                                // Resize the table to include the new header row (hasHeaders = true)
                                int newRowCount = table.DataRange.RowCount + 1; // include the inserted header row
                                table.Resize(firstRow, firstCol, newRowCount, columnCount, true);
                            }
                        }
                        catch (Exception tblEx)
                        {
                            Console.WriteLine($"Error processing table \"{table.DisplayName}\" in sheet \"{sheet.Name}\": {tblEx.Message}");
                        }
                    }
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Modified workbook saved to \"{outputPath}\".");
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
