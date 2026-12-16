// Title: Auto‑fit rows with default height and export Excel workbook to PDF using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells auto‑fit rows only when height is not set before PDF export | How to export an Excel file to PDF after auto‑fitting rows with default height using Aspose.Cells | Aspose.Cells .NET save workbook as PDF while preserving custom row heights | Programmatically auto‑fit rows with default height in Aspose.Cells before PDF conversion | Load workbook, apply selective row height adjustment, and generate PDF with Aspose.Cells C#
// Tags: auto‑fit rows with default height Aspose.Cells | save Excel workbook as PDF Aspose.Cells | selective row height adjustment before PDF conversion C# | load workbook and apply OnlyAuto row fitting workaround | Aspose.Cells PDF export preserving custom row heights

using System;
using System.IO;
using Aspose.Cells;

namespace OnlyAutoPdfDemo
{
    // The example loads an Excel workbook, iterates through rows up to the last data row, auto‑fits only those rows whose height is still at the default value, and then saves the modified workbook directly as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "Sample.xlsx");
                outputPath = Path.Combine(exeDir, "Sample_OnlyAuto.pdf");
                Console.WriteLine("Usage: OnlyAutoPdfDemo.exe <input.xlsx> <output.pdf>");
                Console.WriteLine("No arguments supplied – using default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found – \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Auto‑fit rows that do not have a custom height.
                // Aspose.Cells does not expose a direct OnlyAuto option outside GridWeb,
                // so we manually auto‑fit each row whose height is default.
                Worksheet sheet = workbook.Worksheets[0];
                int maxRow = sheet.Cells.MaxDataRow;
                for (int row = 0; row <= maxRow; row++)
                {
                    // Default row height is 0 (means not set). If height is 0, auto‑fit it.
                    if (sheet.Cells.GetRowHeight(row) == 0)
                    {
                        sheet.AutoFitRow(row);
                    }
                }

                // Save the workbook directly as PDF
                workbook.Save(outputPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF successfully saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
