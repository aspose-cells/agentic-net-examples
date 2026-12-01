// Title: Setting a dynamic worksheet print area that expands with new rows using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set worksheet print area to used range | Update Excel print area after adding rows with Aspose.Cells | How to calculate last data row and set PageSetup.PrintArea dynamically in C# | Programmatically adjust print area in an XLSX file using Aspose.Cells | Load CSV into a workbook and define a dynamic print area with Aspose.Cells
// Tags: Aspose.Cells set worksheet print area | calculate used cell range Aspose.Cells | PageSetup.PrintArea dynamic update | import CSV data Aspose.Cells | expand Excel print area programmatically

using System;
using System.IO;
using Aspose.Cells;

namespace DynamicPrintAreaDemo
{
    // The example creates a workbook, optionally loads CSV data, determines the used cell range, sets the worksheet's print area to that range, adds additional rows, recalculates and updates the print area, and saves the file as an XLSX using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to an optional CSV file that contains data to be imported.
            // If the file does not exist, the program will generate sample data.
            string csvPath = "SampleData.csv";

            // Create a new workbook (default format is XLSX).
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Reference to the cells collection for convenience.
            Cells cells = sheet.Cells;

            // Define the starting cell for the data table.
            const string startCell = "A1";

            // Populate the worksheet with data.
            // If a CSV file exists, load it; otherwise, create sample data.
            try
            {
                if (File.Exists(csvPath))
                {
                    // Load CSV data into the worksheet.
                    // Aspose.Cells can import CSV directly via LoadOptions.
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                    Workbook csvWorkbook = new Workbook(csvPath, loadOptions);
                    Worksheet csvSheet = csvWorkbook.Worksheets[0];

                    // Copy all used cells from the CSV sheet to our target sheet.
                    int maxRow = csvSheet.Cells.MaxDataRow;
                    int maxCol = csvSheet.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell srcCell = csvSheet.Cells[row, col];
                            Cell destCell = cells[row, col];
                            destCell.PutValue(srcCell.Value);
                        }
                    }

                    Console.WriteLine($"Loaded data from \"{csvPath}\" (Rows: {maxRow + 1}, Columns: {maxCol + 1}).");
                }
                else
                {
                    // Create sample header.
                    cells["A1"].PutValue("Item");
                    cells["B1"].PutValue("Category");
                    cells["C1"].PutValue("Quantity");
                    cells["D1"].PutValue("Price");

                    // Add a few sample rows.
                    string[,] sampleData = new string[,]
                    {
                        { "Apple", "Fruit", "50", "0.30" },
                        { "Banana", "Fruit", "30", "0.20" },
                        { "Carrot", "Vegetable", "40", "0.15" }
                    };

                    for (int i = 0; i < sampleData.GetLength(0); i++)
                    {
                        int rowIndex = i + 2; // Data starts at row 2 (A2)
                        cells[$"A{rowIndex}"].PutValue(sampleData[i, 0]);
                        cells[$"B{rowIndex}"].PutValue(sampleData[i, 1]);
                        cells[$"C{rowIndex}"].PutValue(int.Parse(sampleData[i, 2]));
                        cells[$"D{rowIndex}"].PutValue(double.Parse(sampleData[i, 3]));
                    }

                    Console.WriteLine("Created sample data set with 3 rows.");
                }

                // After data insertion, determine the used range.
                int lastRow = cells.MaxDataRow;      // Zero‑based index of the last row containing data.
                int lastCol = cells.MaxDataColumn;   // Zero‑based index of the last column containing data.

                // Convert zero‑based indexes to Excel style addresses.
                string endCell = CellsHelper.CellIndexToName(lastRow, lastCol);

                // Build the print area string (e.g., "A1:D5").
                string printArea = $"{startCell}:{endCell}";

                // Apply the print area to the worksheet.
                sheet.PageSetup.PrintArea = printArea;

                Console.WriteLine($"Print area set to \"{printArea}\" based on current data range.");

                // OPTIONAL: Demonstrate dynamic expansion by adding more rows and updating the print area again.
                // This block can be commented out if not needed.
                AddAdditionalRows(cells, startRow: cells.MaxDataRow + 2, numberOfRows: 2);
                // Re‑calculate the new used range.
                lastRow = cells.MaxDataRow;
                endCell = CellsHelper.CellIndexToName(lastRow, lastCol);
                printArea = $"{startCell}:{endCell}";
                sheet.PageSetup.PrintArea = printArea;
                Console.WriteLine($"After adding rows, updated print area to \"{printArea}\".");

                // Save the workbook to disk.
                string outputPath = "DynamicPrintAreaDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without swallowing them.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.ToString());
            }
        }

        /// <summary>
        /// Adds a specified number of dummy rows to the worksheet starting at a given row index.
        /// This method is used to illustrate how the print area can be updated after new data is appended.
        /// </summary>
        /// <param name="cells">The Cells collection of the target worksheet.</param>
        /// <param name="startRow">Zero‑based index of the first row to insert data into.</param>
        /// <param name="numberOfRows">How many rows to add.</param>
        private static void AddAdditionalRows(Cells cells, int startRow, int numberOfRows)
        {
            // Simple dummy data for demonstration.
            for (int i = 0; i < numberOfRows; i++)
            {
                int rowIdx = startRow + i;
                cells[rowIdx, 0].PutValue($"NewItem{i + 1}");
                cells[rowIdx, 1].PutValue("Misc");
                cells[rowIdx, 2].PutValue(10 + i);
                cells[rowIdx, 3].PutValue(0.99);
            }

            Console.WriteLine($"{numberOfRows} additional rows added starting at Excel row {startRow + 1}.");
        }
    }
}
