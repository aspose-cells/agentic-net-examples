// Title: Convert an XLS workbook to a Markdown file with aligned tables using Aspose.Cells for .NET (C#)
// Common Searches: C# code to export an XLS file to Markdown with properly aligned table columns using Aspose.Cells | How to generate a Markdown document from an Excel workbook and keep table formatting in .NET | Aspose.Cells save workbook as Markdown and adjust column widths programmatically | Convert legacy .xls spreadsheets to .md files with aligned tables in a console application | Sample C# program that reads an XLS, creates temporary Markdown, and aligns tables automatically
// Tags: Aspose.Cells markdown export with column alignment | C# XLS to Markdown conversion utility | align markdown table columns programmatically | temporary file handling for markdown generation | detect markdown table separator lines in C#

using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using Aspose.Cells;

namespace ExcelToMarkdown
{
    // The example loads an XLS workbook with Aspose.Cells, saves it to a temporary Markdown file, reads the generated lines, aligns each table's columns, and writes the final .md file to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the path to the source XLS file.");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            string outputPath;
            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                outputPath = Path.ChangeExtension(inputPath, ".md");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Save to a temporary markdown file using Aspose.Cells built‑in support
                string tempMdPath = Path.GetTempFileName();
                workbook.Save(tempMdPath, SaveFormat.Markdown);

                // Read the generated markdown
                string[] lines = File.ReadAllLines(tempMdPath);

                // Process tables to align columns
                List<string> processedLines = AlignMarkdownTables(lines);

                // Write the final markdown
                File.WriteAllLines(outputPath, processedLines);
                Console.WriteLine($"Markdown file created successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during conversion: {ex.Message}");
            }
        }

        /// <summary>
        /// Aligns all markdown tables in the supplied lines.
        /// It detects table blocks (rows with '|' and a separator line with dashes)
        /// and pads each cell so that columns line up.
        /// </summary>
        private static List<string> AlignMarkdownTables(string[] lines)
        {
            var result = new List<string>();
            int i = 0;
            while (i < lines.Length)
            {
                // Detect start of a table: a line containing at least one pipe character
                if (lines[i].Contains("|"))
                {
                    // Look ahead to see if the next non‑empty line is a separator (---)
                    int sepIndex = i + 1;
                    while (sepIndex < lines.Length && string.IsNullOrWhiteSpace(lines[sepIndex]))
                        sepIndex++;

                    if (sepIndex < lines.Length && IsSeparatorLine(lines[sepIndex]))
                    {
                        // Gather all table rows
                        var tableLines = new List<string>();
                        // Add header row
                        tableLines.Add(lines[i]);
                        // Add separator row
                        tableLines.Add(lines[sepIndex]);

                        int rowIdx = sepIndex + 1;
                        while (rowIdx < lines.Length && lines[rowIdx].Contains("|"))
                        {
                            // Stop if we encounter an empty line or a line that is not a proper table row
                            if (string.IsNullOrWhiteSpace(lines[rowIdx]))
                                break;
                            tableLines.Add(lines[rowIdx]);
                            rowIdx++;
                        }

                        // Align this table
                        var aligned = AlignSingleTable(tableLines);
                        result.AddRange(aligned);

                        // Move i to the line after the processed table
                        i = rowIdx;
                        continue;
                    }
                }

                // Not a table start – copy line as‑is
                result.Add(lines[i]);
                i++;
            }

            return result;
        }

        /// <summary>
        /// Determines whether a line is a markdown table separator (e.g., |---|---|).
        /// </summary>
        private static bool IsSeparatorLine(string line)
        {
            // Remove leading/trailing whitespace
            line = line.Trim();

            // Must contain at least one pipe and a dash
            if (!line.Contains("|") || !line.Contains("-"))
                return false;

            // Split by pipe and ensure each segment is made of dashes (and optional colons for alignment)
            var parts = line.Split('|')
                            .Select(p => p.Trim())
                            .Where(p => p.Length > 0)
                            .ToArray();

            foreach (var part in parts)
            {
                // Valid patterns: --- , :--- , ---: , :---:
                string trimmed = part.Trim(':');
                if (trimmed.Length < 3 || !trimmed.All(c => c == '-'))
                    return false;
            }

            return true;
        }

        /// <summary>
        /// Aligns a single markdown table (including header, separator and data rows).
        /// Returns the aligned lines.
        /// </summary>
        private static List<string> AlignSingleTable(List<string> tableLines)
        {
            // Split each line into cells (ignore the first empty element if line starts with '|')
            var rows = tableLines.Select(line =>
            {
                var cells = line.Split('|')
                                .Select(c => c.Trim())
                                .ToList();

                // Remove possible empty first/last entries caused by leading/trailing pipes
                if (cells.Count > 0 && cells[0] == string.Empty) cells.RemoveAt(0);
                if (cells.Count > 0 && cells[cells.Count - 1] == string.Empty) cells.RemoveAt(cells.Count - 1);
                return cells;
            }).ToList();

            // Determine column count (use the maximum found)
            int columnCount = rows.Max(r => r.Count);

            // Pad rows that have fewer columns with empty strings
            foreach (var row in rows)
            {
                while (row.Count < columnCount)
                    row.Add(string.Empty);
            }

            // Compute max width per column
            int[] maxWidths = new int[columnCount];
            for (int col = 0; col < columnCount; col++)
            {
                maxWidths[col] = rows.Max(r => r[col].Length);
            }

            // Rebuild lines with padded cells
            var alignedLines = new List<string>();
            for (int rowIdx = 0; rowIdx < rows.Count; rowIdx++)
            {
                var cells = rows[rowIdx];
                var paddedCells = new List<string>();
                for (int col = 0; col < columnCount; col++)
                {
                    string cell = cells[col];
                    // For the separator row keep the original dash pattern length
                    if (rowIdx == 1 && IsSeparatorLine(tableLines[1]))
                    {
                        // Preserve alignment markers (:)
                        string original = tableLines[1].Split('|')
                                                        .Select(p => p.Trim())
                                                        .Where(p => p.Length > 0)
                                                        .ElementAtOrDefault(col) ?? "";
                        string leftAlign = original.StartsWith(":") ? ":" : "";
                        string rightAlign = original.EndsWith(":") ? ":" : "";
                        string dashes = new string('-', Math.Max(3, maxWidths[col]));
                        paddedCells.Add($"{leftAlign}{dashes}{rightAlign}");
                    }
                    else
                    {
                        paddedCells.Add(cell.PadRight(maxWidths[col]));
                    }
                }

                string rebuilt = "| " + string.Join(" | ", paddedCells) + " |";
                alignedLines.Add(rebuilt);
            }

            return alignedLines;
        }
    }
}
