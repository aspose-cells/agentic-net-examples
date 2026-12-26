using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetVisibility
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a simple workbook for demonstration
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    CreateSampleWorkbook(inputPath);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Verify that the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    throw new InvalidOperationException("The workbook does not contain any worksheets.");
                }

                // Set the first worksheet (index 0) to invisible
                Worksheet firstSheet = workbook.Worksheets[0];
                firstSheet.IsVisible = false;
                Console.WriteLine($"Worksheet \"{firstSheet.Name}\" visibility set to false.");

                // Save the modified workbook to the output file
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with three worksheets and saves it to the specified path.
        /// </summary>
        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();

            // First sheet (will be hidden later)
            Worksheet sheet1 = wb.Worksheets[0];
            sheet1.Name = "Sheet1";
            sheet1.Cells["A1"].PutValue("Visible data on Sheet1");

            // Second sheet
            Worksheet sheet2 = wb.Worksheets.Add("Sheet2");
            sheet2.Cells["A1"].PutValue("Data on Sheet2");

            // Third sheet
            Worksheet sheet3 = wb.Worksheets.Add("Sheet3");
            sheet3.Cells["A1"].PutValue("Data on Sheet3");

            wb.Save(path, SaveFormat.Xlsx);
            Console.WriteLine($"Sample workbook created at \"{path}\".");
        }
    }
}