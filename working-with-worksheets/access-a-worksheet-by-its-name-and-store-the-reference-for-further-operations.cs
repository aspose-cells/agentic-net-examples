using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetAccessByName
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = Path.Combine(Environment.CurrentDirectory, "SampleWorkbook.xlsx");
            string outputPath = Path.Combine(Environment.CurrentDirectory, "ModifiedWorkbook.xlsx");
            const string targetSheetName = "Data";

            try
            {
                Workbook workbook;

                // Create a new workbook if the input file does not exist.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found at '{inputPath}'. Creating a new workbook.");

                    workbook = new Workbook(); // Default workbook with one sheet named "Sheet1".

                    // Add a new worksheet and set its name.
                    int newIndex = workbook.Worksheets.Add();
                    Worksheet newSheet = workbook.Worksheets[newIndex];
                    newSheet.Name = targetSheetName;

                    // Populate a cell to demonstrate later operations.
                    newSheet.Cells["A1"].PutValue("Initial Value");

                    // Save the newly created workbook for subsequent runs.
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created workbook saved to '{inputPath}'.");
                }
                else
                {
                    // Load the existing workbook.
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }

                // Retrieve the worksheet by its name (manual search).
                Worksheet worksheet = null;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name.Equals(targetSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        worksheet = ws;
                        break;
                    }
                }

                if (worksheet == null)
                {
                    throw new InvalidOperationException($"Worksheet named '{targetSheetName}' was not found in the workbook.");
                }

                // Example operation: write a value to cell B2.
                worksheet.Cells["B2"].PutValue("Updated by Program.cs");
                Console.WriteLine($"Worksheet '{targetSheetName}' accessed successfully. Updated cell B2.");

                // Demonstrate reading a value back.
                object readValue = worksheet.Cells["A1"].Value;
                Console.WriteLine($"Value in A1 before save: {readValue}");

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors without hiding them.
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}