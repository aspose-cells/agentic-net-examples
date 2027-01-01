// Title: Read Excel cell values with German (de-DE) number formatting using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set workbook culture to German (de-DE) for number parsing | Read Excel cell as formatted string respecting locale using Aspose.Cells | Force formula calculation then get locale-aware values in Aspose.Cells .NET | Save Excel workbook with preserved culture settings using Aspose.Cells | How to retrieve custom number format and culture-specific pattern from a cell in Aspose.Cells
// Tags: Workbook.Settings.CultureInfo Aspose.Cells | cell.StringValue locale-aware Aspose.Cells | custom number format culture-specific Aspose.Cells | calculate formulas before reading cells Aspose.Cells | preserve workbook culture on save Aspose.Cells

using System;
using System.Globalization;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, assigns Workbook.Settings.CultureInfo to German (de-DE) so commas are used as decimal separators, forces formula recalculation, reads cells A1, B1, A2, and B2 retrieving both the raw double value and the locale‑aware StringValue along with any custom number formats, and finally saves a copy that retains the culture configuration.
class Program
{
    static void Main(string[] args)
    {
        // Determine the input Excel file path.
        // If a path is supplied as a command‑line argument, use it; otherwise use a default file name.
        string inputPath = args.Length > 0 ? args[0] : "Sample.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            // No special LoadOptions are required for this example.
            Workbook workbook = new Workbook(inputPath);

            // Set the workbook's culture to German (Germany) which uses a comma as the decimal separator.
            // This ensures that number formatting and parsing respect the culture after loading.
            workbook.Settings.CultureInfo = new CultureInfo("de-DE");

            // Optionally, you can also set the region if you want the culture to be derived from a country code.
            // workbook.Settings.Region = CountryCode.Germany;

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Force calculation of any formulas so that we read the latest values.
            workbook.CalculateFormula();

            // Demonstrate reading numeric values with culture‑specific formatting.
            // We'll read cells A1, B1, A2, B2 assuming they contain numbers formatted with the German locale.
            string[] cellNames = { "A1", "B1", "A2", "B2" };

            Console.WriteLine($"Workbook loaded from \"{inputPath}\" with CultureInfo = {workbook.Settings.CultureInfo.Name}");
            Console.WriteLine("Reading cell values with culture‑specific formatting:");
            Console.WriteLine();

            foreach (string name in cellNames)
            {
                Cell cell = cells[name];

                // Raw numeric value (as double). This is culture‑independent.
                double rawNumber = cell.DoubleValue;

                // Formatted string value that respects the workbook's CultureInfo.
                // StringValue uses the style's number format together with the workbook culture.
                string formatted = cell.StringValue;

                // Show the custom number format (if any) and its culture‑adjusted version.
                Style style = cell.GetStyle();
                string customFormat = style.Custom;
                string cultureCustom = style.CultureCustom; // culture‑dependent pattern

                Console.WriteLine($"Cell {name}:");
                Console.WriteLine($"  Raw double value      : {rawNumber}");
                Console.WriteLine($"  Formatted (StringValue) : {formatted}");
                if (!string.IsNullOrEmpty(customFormat))
                {
                    Console.WriteLine($"  Custom format        : {customFormat}");
                    Console.WriteLine($"  CultureCustom format : {cultureCustom}");
                }
                Console.WriteLine();
            }

            // Save a copy of the workbook to demonstrate that the culture setting persists on save.
            string outputPath = "Copy_With_German_Culture.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\" preserving the culture settings.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
