// Title: Convert a tab‑delimited UTF‑8 text file to an XLSX workbook with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load tab separated values from a .txt file and save as .xlsx | How to set custom delimiter when importing TXT into Aspose.Cells workbook in .NET | Using TxtLoadOptions to read UTF‑8 tab‑delimited file and export to Excel with Aspose.Cells | Command‑line utility to convert tab‑delimited text to Excel using Aspose.Cells C# | Aspose.Cells convert TSV file to XLSX with text qualifier handling
// Tags: TxtLoadOptions separator configuration Aspose.Cells | import tab‑delimited TXT into Excel workbook C# | save workbook as Xlsx using Aspose.Cells | UTF‑8 text file handling Aspose.Cells | command‑line conversion utility Aspose.Cells .NET

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace TxtToExcel
{
    // Demonstrates a C# console program that accepts a tab‑delimited UTF‑8 text file, configures TxtLoadOptions with a tab separator and text qualifier, loads the file into an Aspose.Cells Workbook, and saves it as an XLSX file, including basic error handling for missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            //   0 - path to the input tab‑delimited text file
            //   1 - (optional) path for the output XLSX file
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: TxtToExcel <input_tab_delimited_txt> [output_excel.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".xlsx");

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Configure load options for a tab‑delimited file.
                TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                {
                    Separator = '\t',               // Character used as delimiter
                    SeparatorString = "\t",         // String representation of the delimiter
                    HasTextQualifier = true,        // Respect quoted fields
                    TreatConsecutiveDelimitersAsOne = false,
                    Encoding = Encoding.UTF8        // Ensure proper character encoding
                };

                // Load the text file into a workbook using the specified options.
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Save the workbook as an XLSX file.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Conversion succeeded: \"{inputPath}\" → \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Conversion failed:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
