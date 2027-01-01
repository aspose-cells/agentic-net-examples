// Title: C# code to verify that an Excel workbook contains the required “Invoice” and “Summary” worksheets with Aspose.Cells and throw an exception if missing
// Common Searches: C# Aspose.Cells check if workbook contains Invoice and Summary sheets | how to enforce presence of specific worksheets in an Excel file using Aspose.Cells .NET | throw InvalidOperationException when a required worksheet is not found in Aspose.Cells | validate required worksheet names before processing Excel with Aspose.Cells C# | ensure mandatory sheets exist in an Excel workbook loaded by Aspose.Cells
// Tags: Aspose.Cells required sheet verification | C# Excel mandatory worksheet check | InvalidOperationException for missing worksheet Aspose.Cells | Excel workbook sheet presence validation .NET | validate worksheet collection using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetValidator
{
    // The sample loads an Excel file with Aspose.Cells, iterates over a list of required worksheet names ("Invoice" and "Summary"), checks the Workbook.Worksheets collection for each, and throws an InvalidOperationException if any required sheet is absent.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                // Validate command‑line arguments.
                if (args == null || args.Length != 1)
                {
                    Console.WriteLine("Usage: WorksheetValidator <path-to-excel-file>");
                    return;
                }

                string filePath = args[0];

                // Ensure the file exists before attempting to load.
                if (!File.Exists(filePath))
                {
                    throw new FileNotFoundException($"The specified file does not exist: {filePath}");
                }

                // Load the workbook using Aspose.Cells.
                Workbook workbook = new Workbook(filePath);

                // Perform the required worksheet validation.
                ValidateRequiredWorksheets(workbook, new[] { "Invoice", "Summary" });

                Console.WriteLine("Validation succeeded: All required worksheets are present.");
            }
            catch (Exception ex)
            {
                // Any exception is considered a failure of the validation process.
                Console.Error.WriteLine($"Error: {ex.Message}");
                Environment.ExitCode = 1;
            }
        }

        /// <summary>
        /// Checks that each worksheet name in <paramref name="requiredNames"/> exists in the workbook.
        /// Throws an <see cref="InvalidOperationException"/> if any are missing.
        /// </summary>
        /// <param name="workbook">The loaded Aspose.Cells workbook.</param>
        /// <param name="requiredNames">Array of worksheet names that must be present.</param>
        private static void ValidateRequiredWorksheets(Workbook workbook, string[] requiredNames)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (requiredNames == null) throw new ArgumentNullException(nameof(requiredNames));

            WorksheetCollection sheets = workbook.Worksheets;

            foreach (string name in requiredNames)
            {
                // WorksheetCollection provides an indexer by name; it throws if not found,
                // but we prefer an explicit check to control the exception message.
                bool exists = false;
                for (int i = 0; i < sheets.Count; i++)
                {
                    if (string.Equals(sheets[i].Name, name, StringComparison.OrdinalIgnoreCase))
                    {
                        exists = true;
                        break;
                    }
                }

                if (!exists)
                {
                    throw new InvalidOperationException($"Required worksheet '{name}' is missing from the workbook.");
                }
            }
        }
    }
}
