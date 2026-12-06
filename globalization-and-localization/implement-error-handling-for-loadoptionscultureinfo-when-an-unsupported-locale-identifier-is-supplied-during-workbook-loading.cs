// Title: C# example: handling unsupported locale IDs with LoadOptions.CultureInfo when loading an Excel workbook using Aspose.Cells
// Common Searches: how to catch CultureNotFoundException for LoadOptions.CultureInfo in Aspose.Cells C# | fallback to invariant culture when loading Excel with Aspose.Cells and invalid locale | validate locale identifier before setting LoadOptions.CultureInfo in .NET | Aspose.Cells workbook loading error handling for unsupported culture | sample code for loading Excel with custom CultureInfo and error handling in C#
// Tags: LoadOptions.CultureInfo exception handling | invalid locale identifier fallback | Aspose.Cells workbook culture configuration | C# CultureInfo validation for Excel import | error handling for Excel locale in Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace LoadOptionsCultureInfoDemo
{
    // The sample validates the Excel file path, attempts to create a CultureInfo from a user‑provided locale ID, catches CultureNotFoundException to revert to InvariantCulture, and applies the resulting culture to LoadOptions.CultureInfo. It then loads the workbook with robust CellsException handling, demonstrates the active culture by formatting a numeric cell, and saves the file using a name that includes the resolved culture.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            Console.WriteLine("=== Aspose.Cells LoadOptions.CultureInfo Error‑Handling Demo ===");

            if (args.Length < 2)
            {
                Console.WriteLine("Usage: LoadOptionsCultureInfoDemo <excelFilePath> <localeId>");
                Console.WriteLine("Example: LoadOptionsCultureInfoDemo Sample.xlsx en-US");
                return;
            }

            string excelPath = args[0];
            string localeId = args[1];

            // Validate the file existence early to give a clear message.
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                return;
            }

            // Default to invariant culture; will be replaced if locale is valid.
            CultureInfo culture = CultureInfo.InvariantCulture;

            // Attempt to create the CultureInfo instance.
            try
            {
                culture = new CultureInfo(localeId);
                Console.WriteLine($"Locale \"{localeId}\" resolved to CultureInfo: {culture.Name}");
            }
            catch (CultureNotFoundException cnfEx)
            {
                Console.WriteLine($"Warning: The supplied locale identifier \"{localeId}\" is not supported.");
                Console.WriteLine($"Details: {cnfEx.Message}");
                Console.WriteLine("Falling back to invariant culture.");
            }
            catch (Exception ex)
            {
                // Any other unexpected exception while creating CultureInfo.
                Console.WriteLine($"Unexpected error while creating CultureInfo for \"{localeId}\": {ex.Message}");
                Console.WriteLine("Falling back to invariant culture.");
            }

            // Configure LoadOptions with the (possibly fallback) culture.
            LoadOptions loadOptions = new LoadOptions
            {
                CultureInfo = culture
            };

            // Attempt to load the workbook using the configured LoadOptions.
            Workbook workbook = null;
            try
            {
                workbook = new Workbook(excelPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (CellsException cellsEx)
            {
                // Aspose.Cells specific exception – provide detailed information.
                Console.WriteLine("Aspose.Cells failed to load the workbook.");
                Console.WriteLine($"Message: {cellsEx.Message}");
                return;
            }
            catch (Exception ex)
            {
                // Any other exception (e.g., IO issues, format problems).
                Console.WriteLine("An unexpected error occurred while loading the workbook:");
                Console.WriteLine(ex.Message);
                return;
            }

            // Demonstrate that the culture has been applied by reading a numeric cell.
            try
            {
                Worksheet sheet = workbook.Worksheets[0];
                // Ensure there is at least one cell with a numeric value.
                Cell sampleCell = sheet.Cells["A1"];
                if (sampleCell.Type != CellValueType.IsNumeric)
                {
                    // Populate a sample numeric value if the cell is empty or not numeric.
                    sampleCell.PutValue(1234567.89);
                }

                // The string representation will respect the workbook's culture.
                string formattedValue = sampleCell.StringValue;
                Console.WriteLine($"Cell A1 formatted according to culture \"{workbook.Settings.CultureInfo?.Name ?? "null"}\": {formattedValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while accessing cell data:");
                Console.WriteLine(ex.Message);
            }

            // Optionally, save the workbook to verify that the culture persists.
            try
            {
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(excelPath) ?? Environment.CurrentDirectory,
                    $"Processed_{culture.Name}_{Path.GetFileName(excelPath)}");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with applied culture settings.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to save the workbook:");
                Console.WriteLine(ex.Message);
            }

            Console.WriteLine("Demo completed.");
        }
    }
}
