// Title: Detect circular references during Excel formula calculation and log offending cells with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# detect circular reference during CalculateFormula | log cell addresses of circular references in Excel using Aspose.Cells | extract sheet and cell reference from Aspose.Cells exception message | create sample workbook with circular reference A1 B1 Aspose.Cells | handle CalculateFormula exception for circular references in .NET | write circular reference details to a text file with Aspose.Cells
// Tags: circular reference detection Aspose.Cells | Excel formula calculation exception handling C# | regex parsing Excel cell address Aspose.Cells | log circular reference cells .NET | sample workbook with circular reference Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace CircularReferenceDetector
{
    // The example creates or loads an Excel workbook, injects a circular reference (A1 ↔ B1), and runs CalculateFormula with Aspose.Cells. When a circular reference exception occurs, it parses the exception message using a regular expression to extract offending cell addresses (including sheet qualifiers) and writes each address to a log file, while also demonstrating workbook preparation and error handling.
    class Program
    {
        // Path to the input workbook
        private const string InputFile = "input.xlsx";

        // Path to the log file where offending cell addresses will be written
        private const string LogFile = "circular_log.txt";

        static void Main(string[] args)
        {
            // Ensure the log file is clean at each run
            try
            {
                if (File.Exists(LogFile))
                    File.Delete(LogFile);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to delete existing log file: {ex.Message}");
            }

            // Prepare a workbook – if the file does not exist we create a simple one with a circular reference
            Workbook workbook = PrepareWorkbook();

            try
            {
                // Perform formula calculation (circular references will cause an exception)
                workbook.CalculateFormula();
                Console.WriteLine("Formula calculation completed without detecting circular references.");
            }
            catch (Exception ex)
            {
                // Detect circular reference based on exception message
                if (ex.Message.IndexOf("circular reference", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("Circular reference detected!");
                    LogCircularReference(ex);
                }
                else
                {
                    Console.WriteLine($"Unexpected error: {ex.Message}");
                }
            }
        }

        private static Workbook PrepareWorkbook()
        {
            Workbook wb;
            try
            {
                if (File.Exists(InputFile))
                {
                    wb = new Workbook(InputFile);
                    Console.WriteLine($"Loaded workbook \"{InputFile}\".");
                }
                else
                {
                    wb = new Workbook();
                    Worksheet ws = wb.Worksheets[0];
                    Cells cells = ws.Cells;

                    // Create a simple circular reference: A1 = B1, B1 = A1
                    cells["A1"].Formula = "=B1";
                    cells["B1"].Formula = "=A1";

                    // Save the workbook so the user can inspect it later
                    wb.Save(InputFile, SaveFormat.Xlsx);
                    Console.WriteLine($"Created sample workbook \"{InputFile}\" with a circular reference (A1 ↔ B1).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error preparing workbook: {ex.Message}");
                throw;
            }

            return wb;
        }

        private static void LogCircularReference(Exception ex)
        {
            // Use a regular expression to find patterns like A1, $A$1, Sheet1!A1, etc.
            string pattern = @"(?:(?<sheet>[^!]+)!)?(?<cell>\$?[A-Za-z]+\$?\d+)";
            MatchCollection matches = Regex.Matches(ex.Message, pattern);

            if (matches.Count == 0)
            {
                // Fallback – log the whole message if we cannot parse addresses
                WriteLog($"Exception message: {ex.Message}");
                Console.WriteLine($"Exception message: {ex.Message}");
                return;
            }

            foreach (Match match in matches)
            {
                string sheetPart = match.Groups["sheet"].Success ? match.Groups["sheet"].Value + "!" : "";
                string cellPart = match.Groups["cell"].Value;
                string fullAddress = sheetPart + cellPart;

                WriteLog(fullAddress);
                Console.WriteLine($"Offending cell: {fullAddress}");
            }
        }

        private static void WriteLog(string line)
        {
            try
            {
                File.AppendAllText(LogFile, line + Environment.NewLine);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write to log file: {ex.Message}");
            }
        }
    }
}
