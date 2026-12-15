// Title: How to sort worksheet columns ascending left‑to‑right using a numeric row key with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# sort columns by values in a specific row | C# DataSorter left to right row based sorting example | How to perform ascending row‑based sort on a range in Aspose.Cells | Sort worksheet columns using numeric key row with Aspose.Cells .NET | Custom row sort with DataSorter in Aspose.Cells C# code sample
// Tags: DataSorter left-to-right column sorting Aspose.Cells | ascending row‑based sort using numeric key C# | CellArea definition for custom sort Aspose.Cells | sorting worksheet columns by row values .NET | Aspose.Cells custom row sort example

using System;
using Aspose.Cells;

namespace AsposeCellsCustomRowSort
{
    // The sample creates a new workbook, adds header, numeric key, and related data rows, defines a CellArea covering the three rows and columns, configures the workbook's DataSorter to sort left‑to‑right using the second row (index 1) as an ascending key, executes the sort, prints the sorted matrix, and saves the result as CustomRowSortResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // Populate sample data.
                // Row 0 – Header row.
                // Row 1 – Numeric values that will be used as the sort key.
                // Row 2 – Some related data that will move together with the columns.
                // ------------------------------------------------------------
                // Headers
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                // Numeric sort key (row 2, zero‑based index = 1)
                cells["A2"].PutValue(30);   // Product A
                cells["B2"].PutValue(10);   // Product B
                cells["C2"].PutValue(20);   // Product C

                // Associated data (row 3, zero‑based index = 2)
                cells["A3"].PutValue("A‑Desc");
                cells["B3"].PutValue("B‑Desc");
                cells["C3"].PutValue("C‑Desc");

                // ------------------------------------------------------------
                // Define the area that contains the data to be sorted.
                // We include all three rows and the three columns.
                // ------------------------------------------------------------
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,      // first row (header)
                    EndRow = 2,        // last row (associated data)
                    StartColumn = 0,   // first column (A)
                    EndColumn = 2      // last column (C)
                };

                // ------------------------------------------------------------
                // Configure the DataSorter to sort left‑to‑right (row‑based) using
                // the numeric values in row 2 (index 1) as the key.
                // ------------------------------------------------------------
                DataSorter sorter = workbook.DataSorter;
                sorter.SortLeftToRight = true;          // enable row‑based sorting
                sorter.Key1 = 1;                        // row index that contains the key
                sorter.Order1 = SortOrder.Ascending;    // ascending order

                // Perform the sort.
                sorter.Sort(cells, sortArea);

                // ------------------------------------------------------------
                // Output the sorted result to the console for verification.
                // ------------------------------------------------------------
                Console.WriteLine("After custom row‑based ascending sort:");
                for (int row = sortArea.StartRow; row <= sortArea.EndRow; row++)
                {
                    for (int col = sortArea.StartColumn; col <= sortArea.EndColumn; col++)
                    {
                        Console.Write(cells[row, col].StringValue + "\t");
                    }
                    Console.WriteLine();
                }

                // Save the workbook to a file.
                string outputPath = "CustomRowSortResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
