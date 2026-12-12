// Title: Replace a {{Name}} placeholder within a named range of an Excel template using Aspose.Cells for .NET
// Common Searches: C# code to replace {{Name}} token in an Excel named range with Aspose.Cells | how to update placeholder text inside a named range using Aspose.Cells .NET | Aspose.Cells example for iterating cells in a named range and modifying values | replace template variables in Excel workbook named range programmatically | command line tool to substitute {{Name}} in Excel template using Aspose.Cells | load workbook, get named range, replace text Aspose.Cells C#
// Tags: replace placeholder in named range Aspose.Cells | Aspose.Cells modify named range values | C# iterate cells in Excel named range | Aspose.Cells workbook template substitution | update Excel template token .NET | named range text replacement using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace ReplacePlaceholderInNamedRange
{
    // A C# console application that loads an Excel template, retrieves a specified named range (default "TemplateRange"), iterates each cell, replaces any occurrence of the "{{Name}}" placeholder with a supplied actual name, and saves the result to a new file. It includes argument validation, automatic output folder creation, and detailed error handling for missing files or named ranges.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: ReplacePlaceholderInNamedRange.exe <template.xlsx> <output.xlsx> <ActualName> [<NamedRange>]");
                return;
            }

            string templatePath = args[0];
            string outputPath   = args[1];
            string actualName   = args[2];
            string rangeName    = args.Length >= 4 ? args[3] : "TemplateRange";

            // Verify template file exists
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template file \"{templatePath}\" does not exist.");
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
                Console.WriteLine($"Error creating output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(templatePath);

                // Retrieve the named range
                AsposeRange namedRange = workbook.Worksheets.GetRangeByName(rangeName);
                if (namedRange == null)
                {
                    Console.WriteLine($"Error: Named range \"{rangeName}\" not found in the workbook.");

                    // List all named ranges for debugging
                    AsposeRange[] allRanges = workbook.Worksheets.GetNamedRanges();
                    if (allRanges != null && allRanges.Length > 0)
                    {
                        Console.WriteLine("Available named ranges:");
                        foreach (var r in allRanges)
                        {
                            Console.WriteLine($"  Name: {r.Name}, Address: {r.Address}");
                        }
                    }
                    return;
                }

                // Iterate through each cell in the range and replace the placeholder
                for (int row = 0; row < namedRange.RowCount; row++)
                {
                    for (int col = 0; col < namedRange.ColumnCount; col++)
                    {
                        Cell cell = namedRange[row, col];
                        if (cell == null) continue;

                        string cellText = cell.StringValue;
                        if (string.IsNullOrEmpty(cellText)) continue;

                        if (cellText.Contains("{{Name}}"))
                        {
                            string newText = cellText.Replace("{{Name}}", actualName);
                            cell.PutValue(newText);
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Successfully saved the updated workbook to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
