// Title: How to group and collapse rows by Category column in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# code to group rows with the same Category value and hide them in Excel using Aspose.Cells | Aspose.Cells .NET example for creating outline groups based on column data | Programmatically collapse Excel rows by category with Aspose.Cells API | How to use Cells.GroupRows to hide grouped rows in a .xlsx file in C# | Sample workbook generation and row grouping by category using Aspose.Cells for .NET
// Tags: Aspose.Cells group rows by column | Cells.GroupRows method .NET | Excel row outlining with Aspose.Cells | collapse grouped rows C# | category based row grouping Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsRowGroupingDemo
{
    // The example creates a sample workbook if needed, loads an Excel file, iterates through the rows of the first worksheet, groups consecutive rows that share the same Category column value, collapses each group to hide the rows, and saves the modified workbook to a new .xlsx file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Prepare input and output file paths
                // -----------------------------------------------------------------
                string dataFolder = Path.Combine(Environment.CurrentDirectory, "Data");
                if (!Directory.Exists(dataFolder))
                    Directory.CreateDirectory(dataFolder);

                string inputFile = Path.Combine(dataFolder, "input.xlsx");
                string outputFile = Path.Combine(dataFolder, "output_grouped.xlsx");

                // -----------------------------------------------------------------
                // If the input file does not exist, create a sample workbook
                // -----------------------------------------------------------------
                if (!File.Exists(inputFile))
                {
                    CreateSampleWorkbook(inputFile);
                    Console.WriteLine($"Sample workbook created at: {inputFile}");
                }

                // -----------------------------------------------------------------
                // Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputFile);
                Worksheet sheet = workbook.Worksheets[0]; // work with the first sheet
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // Assume the data starts at row 0 (header) and the Category column is A (index 0)
                // -----------------------------------------------------------------
                int headerRow = 0;
                int categoryCol = 0;

                // Determine the last used row
                int lastRow = cells.MaxDataRow; // zero‑based index of the last row that contains data

                if (lastRow <= headerRow)
                {
                    Console.WriteLine("The worksheet does not contain any data rows to group.");
                    return;
                }

                // -----------------------------------------------------------------
                // Group rows by Category
                // -----------------------------------------------------------------
                int groupStart = headerRow + 1; // first data row
                string previousCategory = cells[groupStart, categoryCol].StringValue;

                for (int row = groupStart + 1; row <= lastRow; row++)
                {
                    string currentCategory = cells[row, categoryCol].StringValue;

                    // When the category changes, close the previous group
                    if (!string.Equals(currentCategory, previousCategory, StringComparison.OrdinalIgnoreCase))
                    {
                        // Only group if there is more than one row in the group
                        if (row - 1 > groupStart)
                        {
                            // Group rows and hide them (collapsed view)
                            // The third parameter 'true' means the grouped rows are hidden.
                            cells.GroupRows(groupStart, row - 1, true);
                        }

                        // Start a new group
                        groupStart = row;
                        previousCategory = currentCategory;
                    }
                }

                // Handle the final group (if any)
                if (lastRow > groupStart)
                {
                    cells.GroupRows(groupStart, lastRow, true);
                }

                // -----------------------------------------------------------------
                // Save the result
                // -----------------------------------------------------------------
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved with grouped rows at: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header
            cells[0, 0].PutValue("Category");
            cells[0, 1].PutValue("Item");
            cells[0, 2].PutValue("Quantity");

            // Sample data
            string[,] data = new string[,]
            {
                { "Fruits", "Apple", "10" },
                { "Fruits", "Banana", "15" },
                { "Fruits", "Orange", "12" },
                { "Vegetables", "Carrot", "20" },
                { "Vegetables", "Broccoli", "8" },
                { "Beverages", "Coffee", "30" },
                { "Beverages", "Tea", "25" },
                { "Beverages", "Juice", "18" },
                { "Beverages", "Soda", "22" }
            };

            int startRow = 1;
            for (int i = 0; i < data.GetLength(0); i++)
            {
                for (int j = 0; j < data.GetLength(1); j++)
                {
                    cells[startRow + i, j].PutValue(data[i, j]);
                }
            }

            wb.Save(filePath);
        }
    }
}
