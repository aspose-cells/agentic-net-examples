using System;
using System.IO;
using Aspose.Cells;

namespace DisableErrorChecks
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            // Load an existing workbook if it exists; otherwise create a new one with sample data
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                try
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";

                    // Add some sample data that could trigger the error checks
                    ws.Cells["A1"].PutValue("12345");               // NumbersAsText candidate
                    ws.Cells["A2"].Formula = "=A1+10";              // Consistent formula
                    ws.Cells["A3"].Formula = "=A1+\"text\"";        // Inconsistent formula

                    Console.WriteLine("Created a new workbook with sample data.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create workbook: {ex.Message}");
                    return;
                }
            }

            // Disable specific error checks on all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                try
                {
                    // Clear all error checks (removes NumbersAsText, InconsistentFormula, etc.)
                    sheet.ErrorCheckOptions.Clear();
                    Console.WriteLine($"Cleared error checks on worksheet \"{sheet.Name}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to modify error checks on worksheet \"{sheet.Name}\": {ex.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}