// Title: Sorting Excel rows by a concatenated full‑name helper column with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# sort rows by a formula column that combines first and last name | C# example using DataSorter to order worksheet data by a computed full name column | How to create a temporary helper column for full name and sort Excel data with Aspose.Cells | Remove helper column after sorting rows in Aspose.Cells for .NET | Sorting Excel sheet by concatenated name column without VBA using Aspose.Cells
// Tags: DataSorter sort by computed column Aspose.Cells | concatenate first and last name formula Aspose.Cells | temporary helper column Excel sorting C# | delete column after sorting Aspose.Cells | save sorted workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace SortRowsByHelperColumn
{
    // The example creates a workbook, fills columns with first name, last name, and age, adds a helper column that concatenates first and last names via a formula, evaluates the formulas, configures Aspose.Cells' DataSorter to sort rows ascending by the helper column, applies the sort to the defined range, deletes the temporary helper column, and saves the sorted file as SortedByFullName.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data: First Name (A), Last Name (B), Age (C)
                // Header row
                sheet.Cells["A1"].PutValue("FirstName");
                sheet.Cells["B1"].PutValue("LastName");
                sheet.Cells["C1"].PutValue("Age");

                // Data rows
                sheet.Cells["A2"].PutValue("John");
                sheet.Cells["B2"].PutValue("Doe");
                sheet.Cells["C2"].PutValue(28);

                sheet.Cells["A3"].PutValue("Alice");
                sheet.Cells["B3"].PutValue("Smith");
                sheet.Cells["C3"].PutValue(34);

                sheet.Cells["A4"].PutValue("Bob");
                sheet.Cells["B4"].PutValue("Brown");
                sheet.Cells["C4"].PutValue(22);

                sheet.Cells["A5"].PutValue("Charlie");
                sheet.Cells["B5"].PutValue("Adams");
                sheet.Cells["C5"].PutValue(30);

                // Add a helper column (D) that concatenates FirstName and LastName
                // Header for helper column
                sheet.Cells["D1"].PutValue("FullNameHelper");

                // Apply formula for each data row: =A2&B2 (or =CONCATENATE(A2,B2))
                // We'll use the simple concatenation operator &
                for (int row = 1; row <= 4; row++) // rows 2..5 (zero‑based index)
                {
                    // Formula: =A{row+1}&B{row+1}
                    string formula = $"=A{row + 1}&B{row + 1}";
                    sheet.Cells[row, 3].Formula = formula; // column index 3 = D
                }

                // Calculate formulas so the helper column contains actual text values
                workbook.CalculateFormula();

                // Configure the DataSorter to sort by the helper column (column D, index 3)
                DataSorter sorter = workbook.DataSorter;
                sorter.Order1 = SortOrder.Ascending;   // Ascending order
                sorter.Key1 = 3;                       // Zero‑based column index for D

                // Define the sort range: include all rows and columns that participate in sorting
                // Here we sort rows 2..5 (including header row if you want to keep it unsorted, start at row 1)
                CellArea sortArea = new CellArea
                {
                    StartRow = 1,      // Row 2 (skip header)
                    EndRow = 5,        // Row 6 (last data row)
                    StartColumn = 0,   // Column A
                    EndColumn = 3      // Column D (helper column)
                };

                // Perform the sort
                sorter.Sort(sheet.Cells, sortArea);

                // Optional: remove the helper column after sorting
                sheet.Cells.DeleteColumn(3); // Delete column D (zero‑based index)

                // Save the result to a file
                string outputPath = "SortedByFullName.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook sorted successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
