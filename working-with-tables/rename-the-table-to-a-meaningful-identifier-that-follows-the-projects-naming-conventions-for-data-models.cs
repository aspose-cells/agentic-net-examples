using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject

namespace AsposeCellsTableRenameDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook contains at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.Error.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Access the first worksheet (you can change the index or use a name as required).
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one table (ListObject).
                if (worksheet.ListObjects.Count == 0)
                {
                    Console.Error.WriteLine("Error: No tables (ListObjects) found in the first worksheet.");
                    return;
                }

                // Access the first table.
                ListObject table = worksheet.ListObjects[0];

                // Define a meaningful identifier following typical naming conventions.
                // Example: PascalCase with a suffix indicating its purpose.
                string newTableName = "CustomerDataTable";

                // Validate that the new name does not conflict with existing table display names.
                bool nameExists = false;
                foreach (ListObject existingTable in worksheet.ListObjects)
                {
                    if (string.Equals(existingTable.DisplayName, newTableName, StringComparison.OrdinalIgnoreCase))
                    {
                        nameExists = true;
                        break;
                    }
                }

                if (nameExists)
                {
                    Console.Error.WriteLine($"Error: A table with the name '{newTableName}' already exists in the worksheet.");
                    return;
                }

                // Rename the table using DisplayName (available in all supported versions).
                table.DisplayName = newTableName;
                Console.WriteLine($"Table renamed to '{newTableName}' successfully.");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}