// Title: Search for text using a regular expression inside the named range "LogEntries" with Aspose.Cells for .NET (C#)
// Common Searches: how to perform a regex search in a specific named range using Aspose.Cells C# | C# Aspose.Cells example to find and highlight cells that match a pattern in a named range | using Aspose.Cells to locate error messages in the LogEntries range of an Excel workbook | compile user‑provided regular expression and scan cells in a named range with Aspose.Cells | highlight cells that contain a regex match in an Excel named range via Aspose.Cells .NET
// Tags: regex search within named range Aspose.Cells | apply highlight style to matching cells C# | create AsposeRange from RefersTo address | compile user‑supplied regular expression Aspose.Cells | save workbook with highlighted matches Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace LogEntriesRegexSearch
{
    // The example loads an Excel workbook, resolves the named range "LogEntries", creates an Aspose.Cells Range from its RefersTo address, compiles a user‑supplied regular expression, scans each cell in the range for matches, reports the matching cells, highlights them with a yellow style, and saves a copy of the workbook containing the highlights.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments:
        ///   args[0] – path to the input Excel file (default: "input.xlsx")
        ///   args[1] – regular expression pattern to search (default: @"\bERROR\b")
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Resolve input parameters
            // -----------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";
            string regexPattern = args.Length > 1 ? args[1] : @"\bERROR\b";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Resolve the named range "LogEntries"
            // -----------------------------------------------------------------
            Name logEntriesName = null;
            foreach (Name n in workbook.Worksheets.Names)
            {
                if (string.Equals(n.Text, "LogEntries", StringComparison.OrdinalIgnoreCase))
                {
                    logEntriesName = n;
                    break;
                }
            }

            if (logEntriesName == null)
            {
                Console.Error.WriteLine("Error: Named range \"LogEntries\" was not found in the workbook.");
                return;
            }

            // The RefersTo property returns a string like "=Sheet1!$A$1:$C$10"
            // Remove the leading '=' before creating the range.
            string refersTo = logEntriesName.RefersTo ?? string.Empty;
            if (refersTo.StartsWith("="))
                refersTo = refersTo.Substring(1);

            // Determine the worksheet that contains the range.
            // The address format is SheetName!A1:B10 (or with $ signs).
            string[] parts = refersTo.Split('!');
            if (parts.Length != 2)
            {
                Console.Error.WriteLine($"Unexpected RefersTo format: \"{logEntriesName.RefersTo}\"");
                return;
            }

            string sheetName = parts[0].Trim('\''); // sheet name may be quoted
            string rangeAddress = parts[1];

            Worksheet ws = workbook.Worksheets[sheetName];
            if (ws == null)
            {
                Console.Error.WriteLine($"Error: Worksheet \"{sheetName}\" referenced by the named range does not exist.");
                return;
            }

            // Create the Range object representing the named range.
            AsposeRange logRange;
            try
            {
                logRange = ws.Cells.CreateRange(rangeAddress);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create range from address \"{rangeAddress}\": {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Search using regular expression
            // -----------------------------------------------------------------
            Regex regex;
            try
            {
                regex = new Regex(regexPattern, RegexOptions.Compiled);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Invalid regular expression \"{regexPattern}\": {ex.Message}");
                return;
            }

            List<Cell> matchingCells = new List<Cell>();

            for (int row = 0; row < logRange.RowCount; row++)
            {
                for (int col = 0; col < logRange.ColumnCount; col++)
                {
                    Cell cell = logRange[row, col];
                    if (cell == null) continue; // safety check

                    string cellText = cell.StringValue ?? string.Empty;
                    if (regex.IsMatch(cellText))
                    {
                        matchingCells.Add(cell);
                    }
                }
            }

            // -----------------------------------------------------------------
            // 5. Report results
            // -----------------------------------------------------------------
            Console.WriteLine($"Search pattern: \"{regexPattern}\"");
            Console.WriteLine($"Named range \"LogEntries\" address: {logRange.Address}");
            Console.WriteLine($"Total cells examined: {logRange.RowCount * logRange.ColumnCount}");
            Console.WriteLine($"Matches found: {matchingCells.Count}");

            foreach (Cell match in matchingCells)
            {
                Console.WriteLine($"- Sheet: {ws.Name}, Cell: {match.Name}, Value: \"{match.StringValue}\"");
            }

            // -----------------------------------------------------------------
            // 6. (Optional) Highlight matches in the workbook and save a copy
            // -----------------------------------------------------------------
            if (matchingCells.Count > 0)
            {
                Style highlightStyle = workbook.CreateStyle();
                highlightStyle.ForegroundColor = System.Drawing.Color.Yellow;
                highlightStyle.Pattern = BackgroundType.Solid;

                foreach (Cell match in matchingCells)
                {
                    match.SetStyle(highlightStyle);
                }

                string outputPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_Highlighted.xlsx");

                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Highlighted workbook saved to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to save highlighted workbook: {ex.Message}");
                }
            }
        }
    }
}
