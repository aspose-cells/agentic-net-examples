// Title: Replace a named range with a new address and recalculate formulas in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# replace existing named range with a different address | move a named range to new cells and recalculate formulas using Aspose.Cells | C# code to detach a named range and assign it to another range in Excel with Aspose | update named range address and recalc all formulas Aspose.Cells .NET | load workbook, change named range location, and save file using Aspose.Cells C#
// Tags: named range relocation Aspose.Cells | range address creation Aspose.Cells C# | formula recalculation Aspose.Cells workbook | named range reassignment Aspose.Cells | excel workbook modification Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace ReplaceNamedRangeDemo
{
    // The example loads an Excel workbook, finds a specified named range, detaches its name, creates a new range at a given address on the same worksheet, reassigns the original name to the new range, recalculates all formulas, and saves the updated workbook to the output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 4)
            {
                Console.WriteLine("Usage: ReplaceNamedRangeDemo <inputFile> <namedRange> <newRangeAddress> <outputFile>");
                return;
            }

            string inputFile = args[0];
            string targetRangeName = args[1];
            string newRangeAddress = args[2];
            string outputFile = args[3];

            // Verify input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook \"{inputFile}\" loaded successfully.");

                // Locate the existing named range
                AsposeRange oldRange = workbook.Worksheets.GetRangeByName(targetRangeName);
                if (oldRange == null)
                {
                    Console.WriteLine($"Error: Named range \"{targetRangeName}\" was not found in the workbook.");
                    return;
                }

                // Detach the old name
                oldRange.Name = null;
                Console.WriteLine($"Existing named range \"{targetRangeName}\" detached from its previous address ({oldRange.Address}).");

                // Determine the worksheet for the new range (use the same worksheet as the old range)
                Worksheet targetWorksheet = oldRange.Worksheet ?? workbook.Worksheets[0];

                // Create the new range
                AsposeRange newRange = targetWorksheet.Cells.CreateRange(newRangeAddress);
                if (newRange == null)
                {
                    Console.WriteLine($"Error: Unable to create a range with address \"{newRangeAddress}\" on worksheet \"{targetWorksheet.Name}\".");
                    return;
                }

                // Assign the original name to the new range
                newRange.Name = targetRangeName;
                Console.WriteLine($"New range \"{newRange.Address}\" created and named \"{targetRangeName}\".");

                // Recalculate all formulas
                workbook.CalculateFormula();
                Console.WriteLine("Workbook formulas recalculated.");

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputFile);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
