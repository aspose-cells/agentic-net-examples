// Title: Retrieve and log the ResultRange address of a QueryTable (including ListObject‑linked QueryTable) using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get QueryTable ResultRange address from workbook | how to log QueryTable ResultRange details for each worksheet with Aspose.Cells | retrieve ResultRange of a ListObject linked QueryTable using Aspose.Cells .NET | read QueryTable ResultRange properties (address, rows, columns) in C# | iterate cells inside QueryTable ResultRange with Aspose.Cells
// Tags: Aspose.Cells QueryTable ResultRange extraction | C# Aspose.Cells retrieve QueryTable address | Aspose.Cells ListObject linked QueryTable range | Aspose.Cells read QueryTable result range properties | Aspose.Cells iterate cells in QueryTable ResultRange

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace QueryTableResultRangeDemo
{
    // The example loads an Excel workbook with Aspose.Cells, scans every worksheet, and processes both direct QueryTable collections and QueryTables exposed via ListObjects. For each QueryTable it obtains the read‑only ResultRange, verifies it is not null, and logs the A1 address, zero‑based row/column indices, row and column counts, and the values of each cell in the range, enabling downstream processing.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: QueryTableResultRangeDemo <input‑excel‑file>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                bool anyResultRangeFound = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // 1. Direct QueryTable collection (if the file was created by Excel with a query table)
                    if (sheet.QueryTables != null && sheet.QueryTables.Count > 0)
                    {
                        for (int i = 0; i < sheet.QueryTables.Count; i++)
                        {
                            QueryTable qt = sheet.QueryTables[i];
                            LogResultRange(qt, sheet.Name, i);
                            anyResultRangeFound = true;
                        }
                    }

                    // 2. ListObjects may expose a linked QueryTable via ListObject.QueryTable
                    if (sheet.ListObjects != null && sheet.ListObjects.Count > 0)
                    {
                        for (int i = 0; i < sheet.ListObjects.Count; i++)
                        {
                            ListObject lo = sheet.ListObjects[i];
                            QueryTable linkedQt = lo.QueryTable;
                            if (linkedQt != null)
                            {
                                LogResultRange(linkedQt, sheet.Name, i, isFromListObject: true);
                                anyResultRangeFound = true;
                            }
                        }
                    }
                }

                if (!anyResultRangeFound)
                {
                    Console.WriteLine("No QueryTable with a ResultRange was found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="qt">The QueryTable instance.</param>
        /// <param name="sheetName">Name of the worksheet containing the QueryTable.</param>
        /// <param name="index">Zero‑based index of the QueryTable (or ListObject).</param>
        /// <param name="isFromListObject">Indicates whether the QueryTable originates from a ListObject.</param>
        private static void LogResultRange(QueryTable qt, string sheetName, int index, bool isFromListObject = false)
        {
            // ResultRange is read‑only; it may be null if the query has not been refreshed yet.
            Aspose.Cells.Range resultRange = qt.ResultRange;

            if (resultRange == null)
            {
                Console.WriteLine($"[{sheetName}] {(isFromListObject ? "ListObject" : "QueryTable")} #{index}: ResultRange is null (query may not have been refreshed).");
                return;
            }

            // Output the address in A1 style and additional details useful for downstream processing.
            Console.WriteLine($"[{sheetName}] {(isFromListObject ? "ListObject" : "QueryTable")} #{index}:");
            Console.WriteLine($"    ResultRange Address      : {resultRange.Address}");
            Console.WriteLine($"    First Row (zero‑based)   : {resultRange.FirstRow}");
            Console.WriteLine($"    First Column (zero‑based): {resultRange.FirstColumn}");
            Console.WriteLine($"    Row Count                : {resultRange.RowCount}");
            Console.WriteLine($"    Column Count             : {resultRange.ColumnCount}");

            // Example of downstream usage: iterate cells and output their values.
            Console.WriteLine("    Cell values within ResultRange:");
            foreach (Cell cell in resultRange)
            {
                Console.WriteLine($"        R{cell.Row + 1}C{cell.Column + 1} = {cell.Value}");
            }
        }
    }
}
