using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace RemoveTableColumnDemo
{
    class Program
    {
        /// <summary>
        /// Removes an unwanted column from the first table (ListObject) in the workbook while preserving all other data.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the input Excel file (optional, default: "input.xlsx").
        /// args[1] - Path to the output Excel file (optional, default: "output.xlsx").
        /// args[2] - Column name or zero‑based column index to remove (optional, default: "UnwantedColumn").
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Resolve arguments and set defaults
            // -----------------------------------------------------------------
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";
            string columnIdentifier = args.Length > 2 ? args[2] : "UnwantedColumn";

            try
            {
                // -----------------------------------------------------------------
                // 2. Ensure the input file exists; if not, create a sample workbook
                // -----------------------------------------------------------------
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");

                    Workbook sampleWb = new Workbook();
                    Worksheet sampleWs = sampleWb.Worksheets[0];
                    sampleWs.Name = "SampleData";

                    // Populate sample data
                    sampleWs.Cells["A1"].PutValue("ID");
                    sampleWs.Cells["B1"].PutValue("Name");
                    sampleWs.Cells["C1"].PutValue("UnwantedColumn"); // column we will delete
                    sampleWs.Cells["D1"].PutValue("Score");

                    sampleWs.Cells["A2"].PutValue(1);
                    sampleWs.Cells["B2"].PutValue("Alice");
                    sampleWs.Cells["C2"].PutValue("ToBeRemoved");
                    sampleWs.Cells["D2"].PutValue(85);

                    sampleWs.Cells["A3"].PutValue(2);
                    sampleWs.Cells["B3"].PutValue("Bob");
                    sampleWs.Cells["C3"].PutValue("ToBeRemoved");
                    sampleWs.Cells["D3"].PutValue(92);

                    // Add a table (ListObject) covering the data range
                    int firstRow = 0, firstColumn = 0, totalRows = 3, totalColumns = 4;
                    int tableIndex = sampleWs.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                    ListObject table = sampleWs.ListObjects[tableIndex];
                    // Set a table style; other visual properties use defaults
                    table.TableStyleType = TableStyleType.TableStyleMedium2;

                    // Save the sample workbook so the rest of the code can work uniformly
                    sampleWb.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
                }

                // -----------------------------------------------------------------
                // 3. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 4. Locate the first table (ListObject) in the worksheet
                // -----------------------------------------------------------------
                if (worksheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("No tables (ListObjects) found in the worksheet. Nothing to delete.");
                    return;
                }

                ListObject listObject = worksheet.ListObjects[0];
                Console.WriteLine($"Found table \"{listObject.DisplayName}\" with {listObject.ListColumns.Count} columns.");

                // -----------------------------------------------------------------
                // 5. Determine the column to remove (by name or index)
                // -----------------------------------------------------------------
                int columnIndexToRemove = -1;
                if (int.TryParse(columnIdentifier, out int parsedIndex))
                {
                    // Identifier is an integer index
                    columnIndexToRemove = parsedIndex;
                }
                else
                {
                    // Identifier is a column name – search for it
                    for (int i = 0; i < listObject.ListColumns.Count; i++)
                    {
                        if (string.Equals(listObject.ListColumns[i].Name, columnIdentifier, StringComparison.OrdinalIgnoreCase))
                        {
                            columnIndexToRemove = i;
                            break;
                        }
                    }

                    if (columnIndexToRemove == -1)
                    {
                        Console.WriteLine($"Column name \"{columnIdentifier}\" not found in the table.");
                        return;
                    }
                }

                // Validate index range
                if (columnIndexToRemove < 0 || columnIndexToRemove >= listObject.ListColumns.Count)
                {
                    Console.WriteLine($"Column index {columnIndexToRemove} is out of range (0‑{listObject.ListColumns.Count - 1}).");
                    return;
                }

                // -----------------------------------------------------------------
                // 6. Remove the column while preserving other data
                // -----------------------------------------------------------------
                string removedColumnName = listObject.ListColumns[columnIndexToRemove].Name;
                listObject.ListColumns.RemoveAt(columnIndexToRemove);
                Console.WriteLine($"Column \"{removedColumnName}\" (index {columnIndexToRemove}) removed successfully.");

                // -----------------------------------------------------------------
                // 7. Save the modified workbook
                // -----------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}