using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMultiSheetLookup
{
    public static class MultiSheetLookupHelper
    {
        /// <summary>
        /// Searches every worksheet in the specified workbook for the given lookup value.
        /// Returns the address in "SheetName!A1" format if found; otherwise returns an empty string.
        /// </summary>
        public static string FindAddress(Workbook workbook, string lookupValue)
        {
            if (workbook == null || string.IsNullOrEmpty(lookupValue))
                return string.Empty;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the used range of the current sheet.
                var usedRange = sheet.Cells.MaxDisplayRange; // Aspose.Cells.Range

                // Scan each cell in the used range.
                for (int row = usedRange.FirstRow; row <= usedRange.FirstRow + usedRange.RowCount - 1; row++)
                {
                    for (int col = usedRange.FirstColumn; col <= usedRange.FirstColumn + usedRange.ColumnCount - 1; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        if (cell.Value != null && cell.Value.ToString() == lookupValue)
                        {
                            // Return address in "SheetName!A1" format.
                            return $"{sheet.Name}!{cell.Name}";
                        }
                    }
                }
            }

            return string.Empty;
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the default worksheet and add sample data.
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Employees";
                sheet1.Cells["A1"].PutValue("ID");
                sheet1.Cells["B1"].PutValue("Name");
                sheet1.Cells["A2"].PutValue(101);
                sheet1.Cells["B2"].PutValue("Alice");
                sheet1.Cells["A3"].PutValue(102);
                sheet1.Cells["B3"].PutValue("Bob");

                // Add a second worksheet with more data.
                Worksheet sheet2 = workbook.Worksheets.Add("Departments");
                sheet2.Cells["A1"].PutValue("DeptID");
                sheet2.Cells["B1"].PutValue("DeptName");
                sheet2.Cells["A2"].PutValue(201);
                sheet2.Cells["B2"].PutValue("HR");
                sheet2.Cells["A3"].PutValue(202);
                sheet2.Cells["B3"].PutValue("IT");

                // Add a third worksheet where we will display lookup results.
                Worksheet sheet3 = workbook.Worksheets.Add("Lookup");
                sheet3.Cells["A1"].PutValue("Search Value");
                sheet3.Cells["B1"].PutValue("Result Address");

                // Example lookup values.
                sheet3.Cells["A2"].PutValue(102); // Should find in Employees!A3
                sheet3.Cells["A3"].PutValue("IT"); // Should find in Departments!B3

                // Perform lookups and write results directly to the cells.
                for (int row = 2; row <= 3; row++)
                {
                    string searchVal = sheet3.Cells[$"A{row}"].Value?.ToString() ?? string.Empty;
                    string address = MultiSheetLookupHelper.FindAddress(workbook, searchVal);
                    sheet3.Cells[$"B{row}"].PutValue(address);
                }

                // Output the results to console (optional verification).
                Console.WriteLine($"Lookup result for {sheet3.Cells["A2"].Value}: {sheet3.Cells["B2"].Value}");
                Console.WriteLine($"Lookup result for {sheet3.Cells["A3"].Value}: {sheet3.Cells["B3"].Value}");

                // Define output file path.
                string outputPath = "MultiSheetLookupResult.xlsx";

                // Ensure the directory exists before saving.
                string fullPath = Path.GetFullPath(outputPath);
                string directory = Path.GetDirectoryName(fullPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Save the workbook to a file.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {fullPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}