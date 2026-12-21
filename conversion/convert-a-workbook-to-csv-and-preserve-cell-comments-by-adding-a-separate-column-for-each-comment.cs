// Title: Convert an Excel workbook to CSV while preserving cell comments as separate columns with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export Excel to CSV and include cell comments as extra columns | how to keep Excel comments when converting to CSV using Aspose.Cells | generate CSV from .xlsx with comment columns using Aspose.Cells in .NET | map Excel comment address to CSV field Aspose.Cells C# example
// Tags: Aspose.Cells export worksheet to CSV with comment columns | C# preserve Excel cell comments in CSV output | add separate comment fields during Excel to CSV conversion | comment address mapping to CSV columns Aspose.Cells | CSV generation with UTF-8 encoding and comment columns using Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorkbookToCsvWithComments
{
    // The sample loads an .xlsx workbook with Aspose.Cells, collects all cell comments from the first worksheet, creates distinct headers like "Comment_A1" for each comment, maps each comment to its own CSV column, determines the data range, and writes a UTF‑8 CSV file that contains the original cell values followed by the comment columns, applying proper CSV escaping for commas, quotes, and line breaks.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Resolve input and output paths
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string inputPath = args.Length > 0 ? args[0] : Path.Combine(exeDir, "input.xlsx");
                string outputPath = args.Length > 1 ? args[1] : Path.Combine(exeDir, "output.csv");

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Process each worksheet separately – here we handle only the first one for simplicity
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 1. Gather all comments in the worksheet
                // -----------------------------------------------------------------
                // Each comment is stored in the Comments collection. We will keep a list
                // of (rowIndex, columnIndex, commentText) tuples.
                var commentInfos = new List<(int Row, int Column, string Text)>();
                foreach (Comment comment in sheet.Comments)
                {
                    // Comment.Row and Comment.Column are zero‑based indexes
                    string note = comment.Note ?? string.Empty;
                    commentInfos.Add((comment.Row, comment.Column, note));
                }

                // Build a distinct list of comment column identifiers (e.g., "Comment_A1")
                var commentHeaders = new List<string>();
                var commentAddressMap = new Dictionary<(int Row, int Column), int>(); // maps cell address to extra column index
                for (int i = 0; i < commentInfos.Count; i++)
                {
                    var info = commentInfos[i];
                    string address = CellsHelper.CellIndexToName(info.Row, info.Column);
                    string header = $"Comment_{address}";
                    commentHeaders.Add(header);
                    commentAddressMap[(info.Row, info.Column)] = i; // position in commentHeaders
                }

                // -----------------------------------------------------------------
                // 2. Determine the data range (max row/column that contain data)
                // -----------------------------------------------------------------
                int maxDataRow = cells.MaxDataRow; // zero‑based
                int maxDataColumn = cells.MaxDataColumn; // zero‑based

                // If there are no data cells, we still want to write the header row
                if (maxDataRow < 0) maxDataRow = 0;
                if (maxDataColumn < 0) maxDataColumn = 0;

                // -----------------------------------------------------------------
                // 3. Write CSV
                // -----------------------------------------------------------------
                using (var writer = new StreamWriter(outputPath, false, System.Text.Encoding.UTF8))
                {
                    // 3.1 Write header row: original column headers (A, B, C, ...) + comment columns
                    var headerParts = new List<string>();
                    for (int col = 0; col <= maxDataColumn; col++)
                    {
                        // Use column letters as generic headers
                        headerParts.Add(CellsHelper.ColumnIndexToName(col));
                    }
                    headerParts.AddRange(commentHeaders);
                    writer.WriteLine(string.Join(",", EscapeCsvValues(headerParts)));

                    // 3.2 Write each data row
                    for (int row = 0; row <= maxDataRow; row++)
                    {
                        var rowParts = new List<string>();

                        // Original cell values
                        for (int col = 0; col <= maxDataColumn; col++)
                        {
                            Cell cell = cells[row, col];
                            string cellText = cell?.StringValue ?? string.Empty;
                            rowParts.Add(cellText);
                        }

                        // Comment columns – one entry per comment header
                        for (int c = 0; c < commentHeaders.Count; c++)
                        {
                            // Determine if this row has a comment that belongs to this extra column
                            string commentText = string.Empty;
                            // Find the comment address that maps to this extra column index
                            foreach (var kvp in commentAddressMap)
                            {
                                if (kvp.Value == c && kvp.Key.Row == row)
                                {
                                    // Retrieve the comment text from the stored list
                                    commentText = commentInfos[kvp.Value].Text;
                                    break;
                                }
                            }
                            rowParts.Add(commentText);
                        }

                        writer.WriteLine(string.Join(",", EscapeCsvValues(rowParts)));
                    }
                }

                Console.WriteLine($"Workbook successfully converted to CSV with comments preserved at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a list of strings for CSV output according to RFC 4180.
        /// Fields containing commas, double quotes or line breaks are wrapped in double quotes,
        /// and internal double quotes are escaped by doubling them.
        /// </summary>
        private static IEnumerable<string> EscapeCsvValues(IEnumerable<string> values)
        {
            foreach (var value in values)
            {
                if (value == null)
                {
                    yield return string.Empty;
                    continue;
                }

                bool mustQuote = value.Contains(",") || value.Contains("\"") || value.Contains("\r") || value.Contains("\n");
                if (mustQuote)
                {
                    string escaped = value.Replace("\"", "\"\"");
                    yield return $"\"{escaped}\"";
                }
                else
                {
                    yield return value;
                }
            }
        }
    }
}
