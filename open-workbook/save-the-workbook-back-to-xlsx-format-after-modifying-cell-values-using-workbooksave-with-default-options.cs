// Title: Overwrite an existing XLSX file after editing cells with Aspose.Cells Workbook.Save in C#
// Common Searches: C# how to overwrite an existing Excel file after modifying cells using Aspose.Cells | Aspose.Cells save workbook to same XLSX path without specifying format in .NET | Update cell values and persist changes to original file with Aspose.Cells C# | Using Workbook.Save to overwrite a workbook in a console application | Aspose.Cells default save behavior for XLSX files in C#
// Tags: Workbook.Save with inferred XLSX format | Aspose.Cells cell value update and save | Workbook.Save default format handling | recalculate formulas Aspose.Cells before save | save workbook to original location Aspose.Cells | temporary workbook creation Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSaveExample
{
    // The example loads an XLSX workbook (or creates a temporary one if none is supplied), modifies cells A1, B2, and C3, optionally recalculates formulas, and then overwrites the original file by calling Workbook.Save with only the file path, allowing Aspose.Cells to infer the XLSX format automatically.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                string inputPath;
                string outputPath;

                // Determine input file path
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    inputPath = args[0];
                    Console.WriteLine($"Loading workbook from: {inputPath}");
                }
                else
                {
                    // No valid input provided – create a temporary workbook to work with
                    inputPath = Path.Combine(Path.GetTempPath(), "TempWorkbook.xlsx");
                    Console.WriteLine("No valid input file supplied. Creating a temporary workbook at:");
                    Console.WriteLine(inputPath);
                    CreateSampleWorkbook(inputPath);
                }

                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Access the first worksheet
                    Worksheet worksheet = workbook.Worksheets[0];
                    Cells cells = worksheet.Cells;

                    // Modify some cell values
                    cells["A1"].PutValue("Modified Value");
                    cells["B2"].PutValue(DateTime.Now);
                    cells["C3"].PutValue(12345);

                    // Optionally recalculate formulas if any
                    workbook.CalculateFormula();

                    // Determine output path – overwrite the original file
                    outputPath = inputPath; // saving back to the same file
                    Console.WriteLine($"Saving modified workbook to: {outputPath}");

                    // Save using default options (format inferred from extension)
                    workbook.Save(outputPath);
                }

                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">Full file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            // Ensure the directory exists
            string directory = Path.GetDirectoryName(path);
            if (!Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Create a new workbook and add sample data
            using (Workbook wb = new Workbook())
            {
                Worksheet ws = wb.Worksheets[0];
                Cells c = ws.Cells;

                c["A1"].PutValue("Sample");
                c["B1"].PutValue(100);
                c["A2"].PutValue("Data");
                c["B2"].PutValue(200);

                // Save as XLSX (default format for Save(string))
                wb.Save(path);
            }
        }
    }
}
