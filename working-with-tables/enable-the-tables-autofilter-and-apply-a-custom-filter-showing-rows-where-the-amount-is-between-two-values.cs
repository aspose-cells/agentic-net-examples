using System;
using System.IO;
using Aspose.Cells;

namespace AutoFilterExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate header row
                cells[0, 0].PutValue("ID");
                cells[0, 1].PutValue("Amount");
                cells[0, 2].PutValue("Description");

                // Populate sample data rows
                double[] amounts = { 50, 150, 250, 350, 450, 550 };
                for (int i = 0; i < amounts.Length; i++)
                {
                    int row = i + 1; // data starts at row 2 (index 1)
                    cells[row, 0].PutValue(i + 1);          // ID
                    cells[row, 1].PutValue(amounts[i]);    // Amount
                    cells[row, 2].PutValue($"Item {i + 1}");
                }

                // Define the range that contains the table (including header)
                string tableRange = "A1:C7";

                // Enable AutoFilter on the defined range
                sheet.AutoFilter.Range = tableRange;

                // Apply a custom filter manually: hide rows where Amount is not between 200 and 500 (inclusive)
                for (int i = 0; i < amounts.Length; i++)
                {
                    int rowIndex = i + 1; // data rows start at index 1
                    double amount = amounts[i];
                    // Hide the row if it does not satisfy the condition
                    cells.Rows[rowIndex].IsHidden = !(amount >= 200 && amount <= 500);
                }

                // Save the workbook to a file
                string outputPath = "AutoFilterBetweenValues.xlsx";

                // Ensure the directory exists before saving (handle cases where only a file name is provided)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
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