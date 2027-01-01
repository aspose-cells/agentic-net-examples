// Title: Export an Excel worksheet to a tab‑delimited text file while preserving numeric formatting with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export worksheet to tab delimited .txt preserving number format | How to save Excel as TSV using TxtSaveOptions in Aspose.Cells | Aspose.Cells keep numeric formatting when converting workbook to text file | Save workbook as .txt with tab separator in .NET using Aspose.Cells | Export Excel data to tab‑separated values with Aspose.Cells example
// Tags: Aspose.Cells TxtSaveOptions TabDelimited usage | C# Excel to TSV conversion with Aspose.Cells | Tab delimited export with exact numeric representation | Workbook save as .txt with tab separator | Aspose.Cells numeric format retention in text files

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetToTabDelimited
{
    // The program verifies that 'input.xlsx' exists, loads it into a Workbook, configures TxtSaveOptions with SaveFormat.TabDelimited and a tab character as the separator, then saves the workbook as 'output.txt' while preserving the original numeric formatting; any errors are caught and reported.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.txt";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Configure TxtSaveOptions for tab‑delimited output
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.TabDelimited)
                {
                    Separator = '\t' // Ensure tab character is used as delimiter
                };

                // Save the workbook as a tab‑delimited text file
                workbook.Save(outputFile, saveOptions);

                Console.WriteLine($"Worksheet data exported successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
