// Title: How to save an Aspose.Cells workbook as a semicolon‑delimited CSV file using TxtSaveOptions in C#
// Common Searches: Aspose.Cells C# export worksheet to CSV with semicolon separator | Set custom column delimiter when saving CSV with Aspose.Cells in .NET | Using TxtSaveOptions to generate semicolon‑separated values file in C# | How to change CSV delimiter to ';' using Aspose.Cells API | Save workbook as CSV with non‑comma delimiter using Aspose.Cells for .NET
// Tags: Aspose.Cells TxtSaveOptions delimiter setting | C# generate semicolon‑separated CSV | SaveFormat.Csv custom separator Aspose.Cells | UTF-8 CSV export with semicolon .NET | Workbook to CSV using non‑comma delimiter

using System;
using System.IO;
using Aspose.Cells;

namespace CsvSemicolonExport
{
    // The example creates a new Workbook, fills it with sample data, configures TxtSaveOptions for the CSV format with a semicolon (;) column separator and UTF‑8 encoding, and saves the file as 'output_semicolon.csv'. It demonstrates handling exceptions and prints the saved file path and its contents.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");
                sheet.Cells["A2"].PutValue("John Doe");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Alice");
                sheet.Cells["B3"].PutValue(25);

                // Configure TxtSaveOptions for CSV with semicolon as delimiter
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv);
                saveOptions.Separator = ';';
                saveOptions.Encoding = System.Text.Encoding.UTF8;

                // Define output path
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "output_semicolon.csv");

                // Save the workbook using the custom options
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook successfully saved as CSV with semicolon delimiter to: {outputPath}");

                // Optional: display the saved file content
                Console.WriteLine("\nSaved file content:");
                Console.WriteLine(File.ReadAllText(outputPath));
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while saving the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
