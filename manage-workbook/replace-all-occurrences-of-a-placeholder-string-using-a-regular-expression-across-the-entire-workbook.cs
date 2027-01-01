// Title: Replace placeholder text in all worksheets of an Excel workbook using Aspose.Cells for .NET with regular expressions
// Common Searches: c# replace {{PLACEHOLDER}} in every cell of an Excel file using Aspose.Cells regex | how to use ReplaceOptions with RegexKey to update text across all sheets in Aspose.Cells | Aspose.Cells bulk text substitution with case‑insensitive regular expression in .NET | replace placeholder strings in workbook programmatically with Aspose.Cells C# | regex based find and replace in Excel workbook using Aspose.Cells library
// Tags: Aspose.Cells ReplaceOptions regex replacement | C# bulk placeholder substitution Excel workbook | regular expression text replace across worksheets | case-insensitive find and replace Aspose.Cells | Excel file regex replace using Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing workbook (or creates one), configures ReplaceOptions to enable regular‑expression matching with case‑insensitivity and partial‑cell matching, replaces all occurrences of a {{PLACEHOLDER}} pattern throughout every worksheet, and saves the updated workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output workbooks
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Regular expression pattern that matches the placeholder string.
        // Example placeholder: {{PLACEHOLDER}}
        string placeholderPattern = @"\{\{PLACEHOLDER\}\}";
        string replacementText = "ActualValue";

        try
        {
            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                ws.Cells["A1"].PutValue("This is a {{PLACEHOLDER}} in cell A1.");
                ws.Cells["B2"].PutValue("Another {{PLACEHOLDER}} appears here.");
                ws.Cells["C3"].PutValue("No placeholder in this cell.");

                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a sample workbook with placeholders.");
            }

            // Configure replace options to treat the key as a regular expression.
            ReplaceOptions options = new ReplaceOptions
            {
                RegexKey = true,               // Enable regex matching
                CaseSensitive = false,         // Case‑insensitive matching
                MatchEntireCellContents = false // Allow partial matches inside a cell
            };

            // Perform the replacement across the entire workbook.
            int replacedCount = workbook.Replace(placeholderPattern, replacementText, options);
            Console.WriteLine($"Total replacements made: {replacedCount}");

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
