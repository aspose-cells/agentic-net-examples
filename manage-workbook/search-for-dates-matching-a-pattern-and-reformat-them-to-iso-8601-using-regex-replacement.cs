// Title: Standardize date strings to ISO 8601 in an Excel workbook with Aspose.Cells for .NET using regex
// Common Searches: c# replace mixed date strings with ISO 8601 in Excel using Aspose.Cells | how to use regex to reformat dates in an Aspose.Cells workbook | apply custom number format yyyy‑mm‑dd to DateTime cells with Aspose.Cells C# | convert string dates like 12/31/2020 or 31-12-2020 to ISO 8601 in Excel via Aspose.Cells | process all cells in a workbook to standardize date formats using Aspose.Cells .NET
// Tags: regex date conversion Aspose.Cells | ISO 8601 formatting Excel C# | replace mixed date strings workbook | custom number format DateTime Aspose.Cells | parse multiple date patterns C#

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example loads an .xlsx file with Aspose.Cells, iterates through every worksheet and cell, and uses a compiled regular expression to locate date‑like substrings in string cells. It attempts to parse each match against a set of common date formats and replaces the match with an ISO 8601 (yyyy‑MM‑dd) string. For cells already typed as DateTime, it applies a custom number format "yyyy‑mm‑dd" while preserving the underlying DateTime value. After processing, the workbook is saved to a new file.
class Program
{
    // Regular expression to capture common date patterns (e.g., 12/31/2020, 31-12-2020, 2020.12.31)
    private static readonly Regex DateRegex = new Regex(
        @"\b(?<part1>\d{1,4})[\/\-\.\s](?<part2>\d{1,2})[\/\-\.\s](?<part3>\d{1,4})\b",
        RegexOptions.Compiled);

    // Accepted date formats for parsing after extracting parts
    private static readonly string[] ParseFormats = new[]
    {
        "M/d/yyyy", "MM/dd/yyyy", "d/M/yyyy", "dd/MM/yyyy",
        "yyyy-M-d", "yyyy/MM/dd", "yyyy.M.d", "yyyyMMdd",
        "M-d-yyyy", "d-M-yyyy", "M.d.yyyy", "d.M.yyyy"
    };

    static void Main(string[] args)
    {
        try
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: Program.exe <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath = args.Length >= 2 ? args[1] : Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(inputPath) + "_ISO" + Path.GetExtension(inputPath));

            // Load workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook \"{inputPath}\" with {workbook.Worksheets.Count} worksheet(s).");

            int totalReplacements = 0;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Iterate through all used cells
                foreach (Cell cell in cells)
                {
                    // Process only string values; numeric/date types are handled separately
                    if (cell.Type == CellValueType.IsString && cell.Value != null)
                    {
                        string original = cell.StringValue;
                        string replaced = ReplaceDatesInString(original);
                        if (!original.Equals(replaced))
                        {
                            cell.PutValue(replaced);
                            totalReplacements++;
                        }
                    }
                    // If the cell already contains a DateTime value, enforce ISO format
                    else if (cell.Type == CellValueType.IsDateTime)
                    {
                        DateTime dt = cell.DateTimeValue;
                        // Set ISO 8601 number format
                        Style style = cell.GetStyle();
                        style.Custom = "yyyy-mm-dd";
                        cell.SetStyle(style);
                        // Ensure the underlying value stays the same (DateTime)
                        cell.PutValue(dt);
                        totalReplacements++;
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. {totalReplacements} replacement(s) made.");
            Console.WriteLine($"Saved updated workbook to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unhandled exception: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    private static string ReplaceDatesInString(string input)
    {
        return DateRegex.Replace(input, match =>
        {
            // Extract the three parts
            string p1 = match.Groups["part1"].Value;
            string p2 = match.Groups["part2"].Value;
            string p3 = match.Groups["part3"].Value;

            // Try to construct a date string in several possible orders
            string[] candidates = new[]
            {
                $"{p1}/{p2}/{p3}",
                $"{p2}/{p1}/{p3}",
                $"{p3}/{p1}/{p2}",
                $"{p3}-{p1}-{p2}",
                $"{p3}.{p1}.{p2}"
            };

            foreach (string candidate in candidates)
            {
                if (DateTime.TryParseExact(candidate, ParseFormats, System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out DateTime parsed))
                {
                    // Return ISO 8601 representation
                    return parsed.ToString("yyyy-MM-dd");
                }
            }

            // If none of the candidates parsed, return the original match unchanged
            return match.Value;
        });
    }
}
