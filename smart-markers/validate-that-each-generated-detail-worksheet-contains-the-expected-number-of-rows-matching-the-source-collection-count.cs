// Title: Validate row count of generated Detail worksheets using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells verify that each Detail worksheet has the correct number of rows | How to check row count of worksheets whose name starts with "Detail" in Aspose.Cells | Validate data rows against source collection size in an Aspose.Cells workbook | Use Cells.MaxDataRow to ensure detail sheets contain expected rows in C# | Aspose.Cells .NET compare worksheet row count with List<Dictionary> source
// Tags: Aspose.Cells detail worksheet row validation | C# MaxDataRow usage for row count check | compare worksheet rows with source collection in Aspose.Cells | generate detail sheets from List<Dictionary> in .NET | Aspose.Cells verify header plus data rows

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace DetailWorksheetRowValidator
{
    // The example creates a Workbook, generates two detail worksheets (Detail_Sales and Detail_Inventory) by writing a header row and rows from a List<Dictionary<string, object>> source collection, then iterates over all worksheets whose names start with "Detail". It uses Cells.MaxDataRow to count rows (including the header) and confirms each sheet contains the expected number of rows, outputting validation results to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the source collection that will be used to generate
                //    the detail worksheets. In a real scenario this could be a
                //    DataTable, List<T>, JSON file, etc.
                // -----------------------------------------------------------------
                List<Dictionary<string, object>> sourceCollection = GetSampleSourceCollection();

                // -----------------------------------------------------------------
                // 2. Create a workbook and generate detail worksheets from the
                //    source collection. This step mimics the generation process
                //    that would normally happen elsewhere in the application.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                GenerateDetailWorksheets(workbook, sourceCollection);

                // -----------------------------------------------------------------
                // 3. Validate each detail worksheet. A detail worksheet is defined
                //    as any worksheet whose name starts with "Detail".
                // -----------------------------------------------------------------
                bool allValid = ValidateDetailWorksheets(workbook, sourceCollection.Count);

                // -----------------------------------------------------------------
                // 4. Report the result.
                // -----------------------------------------------------------------
                if (allValid)
                {
                    Console.WriteLine("Validation succeeded: All detail worksheets contain the expected number of rows.");
                }
                else
                {
                    Console.WriteLine("Validation failed: One or more detail worksheets do not match the expected row count.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Returns a sample source collection with a fixed number of rows.
        /// Each row is represented as a dictionary where the key is the column
        /// header and the value is the cell value.
        /// </summary>
        private static List<Dictionary<string, object>> GetSampleSourceCollection()
        {
            var collection = new List<Dictionary<string, object>>();

            // Sample data: 5 rows, 3 columns (Id, Name, Amount)
            for (int i = 1; i <= 5; i++)
            {
                var row = new Dictionary<string, object>
                {
                    { "Id", i },
                    { "Name", $"Item {i}" },
                    { "Amount", i * 10.5 }
                };
                collection.Add(row);
            }

            return collection;
        }

        /// <summary>
        /// Generates one or more detail worksheets in the supplied workbook.
        /// Each worksheet is populated with the rows from the source collection.
        /// </summary>
        /// <param name="workbook">The workbook to which worksheets will be added.</param>
        /// <param name="source">The source collection used to fill the worksheets.</param>
        private static void GenerateDetailWorksheets(Workbook workbook, List<Dictionary<string, object>> source)
        {
            // For demonstration we create two detail worksheets.
            // In a real scenario the number and naming of worksheets may differ.
            string[] detailNames = { "Detail_Sales", "Detail_Inventory" };

            foreach (string sheetName in detailNames)
            {
                // Add a new worksheet and set its name.
                int sheetIndex = workbook.Worksheets.Add();
                Worksheet sheet = workbook.Worksheets[sheetIndex];
                sheet.Name = sheetName;

                // Write header row.
                int colIndex = 0;
                foreach (string header in source[0].Keys)
                {
                    sheet.Cells[0, colIndex].PutValue(header);
                    colIndex++;
                }

                // Write data rows.
                for (int row = 0; row < source.Count; row++)
                {
                    colIndex = 0;
                    foreach (var kvp in source[row])
                    {
                        sheet.Cells[row + 1, colIndex].PutValue(kvp.Value);
                        colIndex++;
                    }
                }
            }

            // OPTIONAL: Save the workbook to disk for manual inspection.
            // string outputPath = "GeneratedDetailWorksheets.xlsx";
            // workbook.Save(outputPath);
        }

        /// <summary>
        /// Validates that every worksheet whose name starts with "Detail"
        /// contains exactly <paramref name="expectedRowCount"/> data rows.
        /// </summary>
        /// <param name="workbook">The workbook containing the worksheets to validate.</param>
        /// <param name="expectedRowCount">
        /// The number of rows that each detail worksheet is expected to have.
        /// This value corresponds to the count of the source collection.
        /// </param>
        /// <returns>True if all detail worksheets match the expected row count; otherwise false.</returns>
        private static bool ValidateDetailWorksheets(Workbook workbook, int expectedRowCount)
        {
            bool allValid = true;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Identify detail worksheets by naming convention.
                if (sheet.Name.StartsWith("Detail", StringComparison.OrdinalIgnoreCase))
                {
                    // Aspose.Cells uses zero‑based indexes.
                    // MaxDataRow returns the index of the last row that contains data.
                    // Adding 1 gives the total number of data rows (including the header row).
                    int maxDataRowIndex = sheet.Cells.MaxDataRow;
                    int actualDataRows = maxDataRowIndex + 1; // includes header row

                    // If the worksheet contains a header row, the expected data rows
                    // are source rows + 1. Adjust accordingly.
                    int expectedDataRows = expectedRowCount + 1; // header + data

                    if (actualDataRows != expectedDataRows)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" validation error:");
                        Console.WriteLine($"  Expected rows (including header): {expectedDataRows}");
                        Console.WriteLine($"  Actual rows (including header) : {actualDataRows}");
                        allValid = false;
                    }
                    else
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" passed validation (Rows: {actualDataRows}).");
                    }
                }
            }

            return allValid;
        }
    }
}
