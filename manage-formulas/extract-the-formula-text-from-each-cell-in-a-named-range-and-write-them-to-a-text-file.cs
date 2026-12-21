// Title: Extract formulas from a named range in an Excel workbook and write them to a text file using Aspose.Cells for .NET (C#)
// Common Searches: how to get cell formulas from a named range with Aspose.Cells in C# | Aspose.Cells C# extract formulas from named range and save to txt | write Excel named range formulas to a text file using Aspose.Cells | retrieve formula strings for each cell in a named range with Aspose.Cells .NET | command line tool to export formulas from a named range to a file using Aspose.Cells
// Tags: Aspose.Cells extract formulas from named range | C# write Excel formulas to text file | Aspose.Cells iterate named range cells | export cell formulas Aspose.Cells .NET | named range processing Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace ExtractFormulaFromNamedRange
{
    // The example validates three command‑line arguments (input workbook path, named range name, and output text file path), loads the workbook with Aspose.Cells, obtains the specified named range (including multiple discrete ranges), iterates through each cell, captures non‑empty Formula values, and writes each cell name with its formula to a text file, creating the output directory as needed and handling errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ExtractFormulaFromNamedRange.exe <inputWorkbookPath> <namedRange> <outputTextFilePath>");
                return;
            }

            string workbookPath = args[0];
            string rangeName = args[1];
            string outputPath = args[2];

            // Verify input workbook exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Input workbook not found: \"{workbookPath}\"");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve the named range definition
                Name namedRange = workbook.Worksheets.Names[rangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Named range \"{rangeName}\" not found in the workbook.");
                    return;
                }

                // A named range can refer to one or more discrete ranges
                AsposeRange[] ranges = namedRange.GetRanges();

                using (StreamWriter writer = new StreamWriter(outputPath, false))
                {
                    foreach (AsposeRange range in ranges)
                    {
                        // Iterate through each cell in the range
                        for (int row = 0; row < range.RowCount; row++)
                        {
                            for (int col = 0; col < range.ColumnCount; col++)
                            {
                                Cell cell = range[row, col];
                                string formula = cell.Formula; // Empty if no formula

                                if (!string.IsNullOrEmpty(formula))
                                {
                                    writer.WriteLine($"{cell.Name}: {formula}");
                                }
                            }
                        }
                    }
                }

                Console.WriteLine($"Formula extraction completed. Results saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
