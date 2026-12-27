using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsListObjectFilter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // The input file must contain a table (ListObject) with a column named "Region".
            string inputFile = "input.xlsx";
            string outputFile = "filtered_output.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook with a table.
                if (!File.Exists(inputFile))
                {
                    CreateSampleWorkbook(inputFile);
                    Console.WriteLine($"Sample input file \"{inputFile}\" created.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Assume the table is on the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Retrieve the collection of ListObjects (tables) on the worksheet.
                ListObjectCollection tables = worksheet.ListObjects;

                if (tables.Count == 0)
                {
                    Console.WriteLine("No tables (ListObjects) found in the worksheet.");
                    return;
                }

                // Use the first table (or retrieve by name if needed).
                ListObject table = tables[0];

                // Ensure the table has an AutoFilter applied.
                table.HasAutoFilter = true;

                // Find the zero‑based column index of the "Region" column in the worksheet.
                int regionColumnIndex = -1;
                foreach (ListColumn col in table.ListColumns)
                {
                    if (string.Equals(col.Name, "Region", StringComparison.OrdinalIgnoreCase))
                    {
                        // ListColumn.Range.FirstColumn gives the worksheet column index.
                        regionColumnIndex = col.Range.FirstColumn;
                        break;
                    }
                }

                if (regionColumnIndex == -1)
                {
                    Console.WriteLine("Column \"Region\" not found in the table.");
                    return;
                }

                // Apply the filter: show only rows where Region equals "East".
                table.AutoFilter.Filter(regionColumnIndex, "East");
                table.AutoFilter.Refresh();

                // Save the workbook with the applied filter.
                workbook.Save(outputFile);
                Console.WriteLine($"Filter applied successfully. Saved to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a table with a "Region" column.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row
            cells[0, 0].PutValue("ID");
            cells[0, 1].PutValue("Region");
            cells[0, 2].PutValue("Value");

            // Sample data
            string[] regions = { "East", "West", "North", "South", "East" };
            for (int i = 0; i < regions.Length; i++)
            {
                cells[i + 1, 0].PutValue(i + 1);
                cells[i + 1, 1].PutValue(regions[i]);
                cells[i + 1, 2].PutValue((i + 1) * 10);
            }

            // Add a ListObject (table) covering the data range.
            int tableIndex = ws.ListObjects.Add(0, 0, regions.Length, 2, true);
            ListObject table = ws.ListObjects[tableIndex];
            table.DisplayName = "SampleTable";

            wb.Save(path);
        }
    }
}