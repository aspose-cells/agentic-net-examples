// Title: Convert an Excel .xlsx workbook to a pipe‑delimited TXT file using Aspose.Cells TxtSaveOptions in C#
// Common Searches: C# Aspose.Cells export worksheet to pipe separated text file | Set custom delimiter for TxtSaveOptions when saving Excel as TXT in .NET | Convert XLSX to pipe delimited TXT with UTF‑8 encoding using Aspose.Cells | Save only active sheet as pipe delimited text using Aspose.Cells C# | Sample code for converting Excel to pipe‑delimited file with Aspose.Cells
// Tags: Aspose.Cells TxtSaveOptions pipe delimiter | C# export Excel to pipe delimited TXT | SaveFormat.Txt custom separator .NET | UTF-8 pipe delimited text conversion Aspose | Export active worksheet as TXT Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExcelToPipeDelimitedTxt
{
    // The example loads an Excel workbook (or creates a sample one), configures TxtSaveOptions with a pipe ('|') separator, UTF‑8 encoding, and ExportAllSheets set to false, then saves the active worksheet as a pipe‑delimited TXT file using Aspose.Cells for .NET.
    class Program
    {
        static int Main(string[] args)
        {
            try
            {
                // Determine input and output file paths
                string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
                string outputPath = args.Length > 1 ? args[1] : "output.txt";

                // If the input Excel file does not exist, create a simple sample workbook
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");

                    Workbook sampleWorkbook = new Workbook();
                    Worksheet sheet = sampleWorkbook.Worksheets[0];

                    sheet.Cells["A1"].PutValue("Name");
                    sheet.Cells["B1"].PutValue("Age");
                    sheet.Cells["A2"].PutValue("John");
                    sheet.Cells["B2"].PutValue(30);
                    sheet.Cells["A3"].PutValue("Jane");
                    sheet.Cells["B3"].PutValue(25);

                    // Save the sample workbook as XLSX so it can be used for conversion
                    sampleWorkbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Load the workbook from the specified Excel file
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);

                // Configure TxtSaveOptions for pipe‑delimited output
                TxtSaveOptions txtOptions = new TxtSaveOptions
                {
                    // Use the pipe character as the field separator
                    Separator = '|',
                    SeparatorString = "|",

                    // UTF‑8 encoding ensures all characters are preserved
                    Encoding = Encoding.UTF8,

                    // Export only the active sheet (behaves like Excel's default)
                    ExportAllSheets = false
                };

                // Save the workbook as a pipe‑delimited text file
                Console.WriteLine($"Saving workbook as pipe‑delimited text to \"{outputPath}\"...");
                workbook.Save(outputPath, txtOptions);

                Console.WriteLine("Conversion completed successfully.");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
        }
    }
}
