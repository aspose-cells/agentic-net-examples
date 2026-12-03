// Title: Convert Excel workbook worksheets to GitHub‑flavored Markdown tables with Aspose.Cells for .NET (C#)
// Common Searches: how to use Aspose.Cells in C# to create a markdown table from an Excel sheet | C# code to export each worksheet of an .xlsx file to a .md file | generate GitHub compatible markdown tables from Excel data using Aspose.Cells | escape pipe and backtick characters when converting Excel cells to markdown in C# | save worksheet names as safe file names while exporting to markdown with Aspose.Cells
// Tags: Aspose.Cells generate markdown table | C# export worksheet to markdown file | Excel to GitHub markdown conversion | markdown cell value escaping pipe backtick | filesystem safe worksheet filename | max data row column extraction Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace WorkbookToMarkdown
{
    // The sample loads an Excel workbook with Aspose.Cells, iterates through all worksheets, and writes each one to a separate GitHub‑flavored Markdown (.md) file. Column headers are generated from column letters, data rows are rendered as markdown table rows, and cell values are escaped for pipe and backtick characters. Worksheet names are sanitized for file‑system safety, and all files are saved using UTF‑8 encoding.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: WorkbookToMarkdown <inputWorkbookPath> [outputDirectory]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputDir = args.Length > 1 ? args[1] : Directory.GetCurrentDirectory();
                if (!Directory.Exists(outputDir))
                {
                    Console.WriteLine($"Output directory \"{outputDir}\" does not exist. Creating it.");
                    Directory.CreateDirectory(outputDir);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{Path.GetFileName(inputPath)}\" with {workbook.Worksheets.Count} worksheet(s).");

                // Process each worksheet
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string markdown = GenerateMarkdownTable(sheet);
                    if (string.IsNullOrWhiteSpace(markdown))
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains no data. Skipping markdown generation.");
                        continue;
                    }

                    string safeSheetName = MakeFileSystemSafeName(sheet.Name);
                    string outputPath = Path.Combine(outputDir, $"{safeSheetName}.md");
                    File.WriteAllText(outputPath, markdown, Encoding.UTF8);
                    Console.WriteLine($"Generated markdown for worksheet \"{sheet.Name}\" -> \"{outputPath}\"");
                }

                Console.WriteLine("Processing completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates a GitHub‑flavored markdown table from the supplied worksheet.
        /// </summary>
        /// <param name="sheet">The worksheet to convert.</param>
        /// <returns>A string containing the markdown representation, or null/empty if the sheet has no data.</returns>
        private static string GenerateMarkdownTable(Worksheet sheet)
        {
            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow;      // Zero‑based index of the last row containing data
            int maxCol = cells.MaxDataColumn;   // Zero‑based index of the last column containing data

            // If the sheet is empty, return null
            if (maxRow < 0 || maxCol < 0)
                return null;

            StringBuilder sb = new StringBuilder();

            // Optional: Add a title for the worksheet
            sb.AppendLine($"# Worksheet: {sheet.Name}");
            sb.AppendLine();

            // Build header row using column letters (A, B, C, ...)
            sb.Append("|");
            for (int col = 0; col <= maxCol; col++)
            {
                string colName = CellsHelper.ColumnIndexToName(col);
                sb.Append($" {EscapeMarkdown(colName)} |");
            }
            sb.AppendLine();

            // Separator row required by GitHub markdown
            sb.Append("|");
            for (int col = 0; col <= maxCol; col++)
            {
                sb.Append(" --- |");
            }
            sb.AppendLine();

            // Data rows
            for (int row = 0; row <= maxRow; row++)
            {
                sb.Append("|");
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    string cellText = cell?.StringValue ?? string.Empty;
                    sb.Append($" {EscapeMarkdown(cellText)} |");
                }
                sb.AppendLine();
            }

            return sb.ToString();
        }

        /// <summary>
        /// Escapes markdown special characters in a cell value.
        /// Currently escapes pipe (|) and backticks (`) to avoid breaking the table format.
        /// </summary>
        private static string EscapeMarkdown(string text)
        {
            if (string.IsNullOrEmpty(text))
                return string.Empty;

            // Replace pipe with escaped version
            text = text.Replace("|", "\\|");
            // Replace backticks with escaped version
            text = text.Replace("`", "\\`");
            // Trim trailing spaces to keep markdown tidy
            return text.Trim();
        }

        /// <summary>
        /// Makes a string safe for use as a file name by removing or replacing invalid characters.
        /// </summary>
        private static string MakeFileSystemSafeName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
