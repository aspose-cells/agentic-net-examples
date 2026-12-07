// Title: Create a C# console application that writes Excel worksheet error‑checking options to a text file using Aspose.Cells for .NET
// Common Searches: how to list Excel error‑checking settings with Aspose.Cells in C# | export worksheet validation options to a txt report using Aspose.Cells .NET | C# code to retrieve ErrorCheckOptionCollection from a workbook with Aspose.Cells | generate validation error log from an Excel file using Aspose.Cells library | use reflection to access ErrorCheckOption methods in Aspose.Cells C# | save Excel error‑check ranges to a text file programmatically
// Tags: Aspose.Cells export error‑check options txt | C# extract worksheet validation settings Aspose.Cells | generate Excel error‑checking report .NET | reflection helpers for Aspose.Cells ErrorCheckOption | write validation error log from workbook C#

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

namespace ValidationErrorExporter
{
    // A C# console program that loads an Excel workbook with Aspose.Cells, iterates each worksheet's ErrorCheckOptionCollection, extracts each option's ErrorCheckType, enabled state, and applied CellArea ranges, and writes the details to a validation_errors.txt file. Includes reflection‑based extension methods to handle version differences in the Aspose.Cells API.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine input and output paths.
            // -----------------------------------------------------------------
            string inputPath;
            string outputPath = "validation_errors.txt";

            if (args.Length >= 1)
            {
                inputPath = args[0];
            }
            else
            {
                // Default sample file – replace with a real file when running the program.
                inputPath = "sample.xlsx";
                Console.WriteLine($"No input file supplied. Using default: {inputPath}");
            }

            // Ensure the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 2. Load the workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);

                // Prepare the writer for the report.
                using (StreamWriter writer = new StreamWriter(outputPath, false))
                {
                    writer.WriteLine($"Validation Error Report for \"{Path.GetFileName(inputPath)}\"");
                    writer.WriteLine($"Generated on {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
                    writer.WriteLine(new string('=', 80));
                    writer.WriteLine();

                    // -----------------------------------------------------------------
                    // 3. Iterate through each worksheet and collect error‑checking data.
                    // -----------------------------------------------------------------
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        writer.WriteLine($"Worksheet: {sheet.Name}");
                        writer.WriteLine(new string('-', 40));

                        // Access the collection of error‑check options.
                        ErrorCheckOptionCollection options = sheet.ErrorCheckOptions;

                        if (options == null || options.Count == 0)
                        {
                            writer.WriteLine("  No error‑checking options defined.");
                            writer.WriteLine();
                            continue;
                        }

                        // Iterate over each ErrorCheckOption.
                        for (int i = 0; i < options.Count; i++)
                        {
                            ErrorCheckOption option = options[i];

                            // Retrieve the type of error being checked.
                            ErrorCheckType checkType = option.GetErrorCheckType();

                            writer.WriteLine($"  Option {i + 1}:");
                            writer.WriteLine($"    ErrorCheckType : {checkType}");

                            // Determine whether this check is enabled.
                            bool isEnabled = option.IsErrorCheckEnabled();
                            writer.WriteLine($"    Enabled        : {isEnabled}");

                            // Retrieve the ranges to which this option applies.
                            int rangeCount = option.GetCountOfRange();
                            writer.WriteLine($"    Applied Ranges : {rangeCount}");

                            for (int r = 0; r < rangeCount; r++)
                            {
                                // Each range is represented by a CellArea.
                                CellArea area = option.GetRange(r);
                                writer.WriteLine($"      Range {r + 1}: {area.StartRow},{area.StartColumn} - {area.EndRow},{area.EndColumn}");
                            }

                            writer.WriteLine();
                        }

                        writer.WriteLine();
                    }

                    writer.WriteLine("End of Report");
                }

                Console.WriteLine($"Validation error report successfully written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Log unexpected errors.
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                try
                {
                    File.AppendAllText(outputPath, $"Fatal error: {ex}{Environment.NewLine}");
                }
                catch
                {
                    // Swallow any secondary errors while writing the log.
                }
            }
        }
    }

    // -----------------------------------------------------------------
    // Extension helpers for ErrorCheckOption (using reflection to bridge
    // possible differences across Aspose.Cells versions).
    // -----------------------------------------------------------------
    internal static class ErrorCheckOptionExtensions
    {
        public static ErrorCheckType GetErrorCheckType(this ErrorCheckOption option)
        {
            // Prefer the SDK method GetErrorCheckType().
            MethodInfo method = option.GetType().GetMethod("GetErrorCheckType", Type.EmptyTypes);
            if (method != null)
            {
                return (ErrorCheckType)method.Invoke(option, null);
            }

            // Fallback to a property named "ErrorCheckType".
            PropertyInfo prop = option.GetType().GetProperty("ErrorCheckType", BindingFlags.Public | BindingFlags.Instance);
            if (prop != null)
            {
                return (ErrorCheckType)prop.GetValue(option);
            }

            // Default to the enum's default value if not found.
            return default;
        }

        public static bool IsErrorCheckEnabled(this ErrorCheckOption option)
        {
            // Try to invoke GetErrorCheckEnabled(ErrorCheckType) if available.
            MethodInfo method = option.GetType().GetMethod("GetErrorCheckEnabled", new[] { typeof(ErrorCheckType) });
            if (method != null)
            {
                ErrorCheckType type = option.GetErrorCheckType();
                return (bool)method.Invoke(option, new object[] { type });
            }

            // If no such method, assume the option is enabled (common case).
            return true;
        }

        public static CellArea GetRange(this ErrorCheckOption option, int index)
        {
            // The SDK provides GetRange(int) method.
            MethodInfo method = option.GetType().GetMethod("GetRange", new[] { typeof(int) });
            if (method != null)
            {
                return (CellArea)method.Invoke(option, new object[] { index });
            }

            // Return an empty area if the method is unavailable.
            return new CellArea();
        }
    }
}
