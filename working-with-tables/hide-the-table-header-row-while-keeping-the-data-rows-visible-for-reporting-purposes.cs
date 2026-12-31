using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject

namespace HideTableHeaderExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Assume the first worksheet contains the table
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet has at least one table (ListObject)
                if (worksheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("Error: No tables (ListObjects) found in the worksheet.");
                    return;
                }

                // Get the first table
                ListObject table = worksheet.ListObjects[0];

                // Hide the table header row while keeping data rows visible
                table.ShowHeaderRow = false;

                // Optional: hide the physical row that contains the header
                // int headerRowIndex = table.StartRow;
                // worksheet.Rows[headerRowIndex].IsHidden = true;

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);

                Console.WriteLine($"Successfully hid the table header row. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}