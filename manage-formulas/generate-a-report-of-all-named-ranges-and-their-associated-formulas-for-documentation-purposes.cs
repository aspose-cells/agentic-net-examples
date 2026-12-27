using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace NamedRangesReport
{
    class Program
    {
        /// <summary>
        /// Generates a CSV report of all named ranges in an Excel workbook and their associated formulas.
        /// Usage: NamedRangesReport.exe &lt;inputWorkbookPath&gt; [outputReportPath]
        /// If the output path is omitted, a file named "NamedRangesReport.csv" will be created
        /// in the same directory as the input workbook.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No input workbook path supplied.");
                    Console.WriteLine("Usage: NamedRangesReport.exe <inputWorkbookPath> [outputReportPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    outputPath = args[1];
                }
                else
                {
                    string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                    outputPath = Path.Combine(directory, "NamedRangesReport.csv");
                }

                // Ensure the output directory exists
                try
                {
                    string outDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                    {
                        Directory.CreateDirectory(outDir);
                    }
                }
                catch (Exception dirEx)
                {
                    Console.WriteLine($"Warning: Could not verify/create output directory. {dirEx.Message}");
                }

                // Load the workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine($"Error loading workbook: {loadEx.Message}");
                    return;
                }

                // Access the collection of defined names (named ranges)
                NameCollection definedNames = workbook.Worksheets.Names;

                // Write CSV report
                try
                {
                    using (StreamWriter writer = new StreamWriter(outputPath, false, Encoding.UTF8))
                    {
                        writer.WriteLine("Name,RefersTo"); // CSV header

                        foreach (Aspose.Cells.Name definedName in definedNames)
                        {
                            // 'Text' holds the name of the defined range in Aspose.Cells
                            string safeName = EscapeCsv(definedName.Text);
                            string safeRefersTo = EscapeCsv(definedName.RefersTo);
                            writer.WriteLine($"{safeName},{safeRefersTo}");
                        }
                    }

                    Console.WriteLine($"Report generated successfully: {outputPath}");
                    Console.WriteLine($"Total named ranges processed: {definedNames.Count}");
                }
                catch (Exception writeEx)
                {
                    Console.WriteLine($"Error writing report: {writeEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while generating the report:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a string for safe inclusion in a CSV file.
        /// Encloses the field in double quotes if it contains a comma, quote, or newline.
        /// Double quotes inside the field are escaped by doubling them.
        /// </summary>
        private static string EscapeCsv(string? field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return field;
            }
        }
    }
}