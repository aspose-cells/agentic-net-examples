// Title: Apply QuotePrefix to every cell in a worksheet using StyleFlag with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply QuotePrefix to all cells in a worksheet | How to use StyleFlag to set QuotePrefix for an entire sheet with Aspose.Cells | Batch update QuotePrefix property for every cell using Aspose.Cells .NET | Programmatically apply QuotePrefix style to a whole worksheet in C#
// Tags: QuotePrefix StyleFlag Aspose.Cells | bulk QuotePrefix formatting Aspose.Cells | worksheet-wide style update C# | Aspose.Cells selective property styling | cell collection style application Aspose.Cells

using System;
using Aspose.Cells;

namespace QuotePrefixBatchUpdate
{
    // The example loads an Excel workbook, selects a target worksheet (by name, index, or defaults to the first), creates a style with QuotePrefix enabled, configures a StyleFlag to affect only the QuotePrefix property, applies the style to the worksheet's entire Cells collection, and saves the updated workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Error: Insufficient arguments.");
                Console.WriteLine("Usage: QuotePrefixBatchUpdate.exe <inputFilePath> <outputFilePath> [worksheetNameOrIndex]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string worksheetIdentifier = args.Length >= 3 ? args[2] : null;

            // Verify input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Determine the target worksheet
                Worksheet worksheet = null;
                if (string.IsNullOrEmpty(worksheetIdentifier))
                {
                    // Default to first worksheet
                    worksheet = workbook.Worksheets[0];
                }
                else
                {
                    // Try to parse as integer index first
                    if (int.TryParse(worksheetIdentifier, out int sheetIndex))
                    {
                        if (sheetIndex < 0 || sheetIndex >= workbook.Worksheets.Count)
                        {
                            Console.WriteLine($"Error: Worksheet index {sheetIndex} is out of range.");
                            return;
                        }
                        worksheet = workbook.Worksheets[sheetIndex];
                    }
                    else
                    {
                        // Treat as worksheet name
                        worksheet = workbook.Worksheets[worksheetIdentifier];
                        if (worksheet == null)
                        {
                            Console.WriteLine($"Error: Worksheet named \"{worksheetIdentifier}\" not found.");
                            return;
                        }
                    }
                }

                // Create a style with QuotePrefix set to true
                Style quotePrefixStyle = workbook.CreateStyle();
                quotePrefixStyle.QuotePrefix = true;

                // Create a StyleFlag that enables only the QuotePrefix property
                StyleFlag flag = new StyleFlag
                {
                    QuotePrefix = true
                };

                // Apply the style to every cell in the worksheet
                // Cells.ApplyStyle applies the style to the entire Cells collection of the worksheet
                worksheet.Cells.ApplyStyle(quotePrefixStyle, flag);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Success: QuotePrefix applied to all cells in worksheet \"{worksheet.Name}\".");
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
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
