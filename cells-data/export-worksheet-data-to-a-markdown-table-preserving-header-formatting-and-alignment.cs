// Title: Export an Excel worksheet to a Markdown table with bold headers and column alignment using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export worksheet to markdown with header bold formatting | How to generate a markdown table from an .xlsx file preserving column alignment in .NET | Aspose.Cells create markdown file from used range and escape pipe characters | Convert Excel sheet to markdown table with alignment markers using Aspose.Cells C# | Save Excel data as markdown table while keeping header styles in C#
// Tags: Aspose.Cells markdown export operation | preserve bold headers during markdown conversion | column alignment markers for markdown tables | sanitize markdown pipe characters | convert used range to markdown file with Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportWorksheetToMarkdown
{
    // This C# example loads an .xlsx workbook (creating a sample file if missing), reads the first worksheet’s used range, and writes its contents to a .md file as a Markdown table. Header cells are checked for bold font and wrapped with **, column alignments are translated to Markdown alignment markers, and cell text is escaped to protect pipe and backslash characters.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.md";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Use the first worksheet
                Cells cells = worksheet.Cells;

                // Determine the used range
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                if (maxRow < 0 || maxCol < 0)
                {
                    Console.WriteLine("The worksheet is empty. No markdown will be generated.");
                    return;
                }

                // Build markdown table
                StringBuilder mdBuilder = new StringBuilder();

                // 1. Header row (assume first row is header)
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell headerCell = cells[0, col];
                    string headerText = GetCellStringValue(headerCell);
                    Style headerStyle = headerCell.GetStyle();

                    // Preserve bold formatting by wrapping with ** if the font is bold
                    if (headerStyle.Font.IsBold)
                    {
                        headerText = $"**{EscapeMarkdown(headerText)}**";
                    }
                    else
                    {
                        headerText = EscapeMarkdown(headerText);
                    }

                    mdBuilder.Append("| ").Append(headerText).Append(' ');
                }
                mdBuilder.AppendLine("|");

                // 2. Alignment row based on header cell alignment
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell headerCell = cells[0, col];
                    Style style = headerCell.GetStyle();
                    string alignmentMarker = GetMarkdownAlignmentMarker(style.HorizontalAlignment);
                    mdBuilder.Append("| ").Append(alignmentMarker).Append(' ');
                }
                mdBuilder.AppendLine("|");

                // 3. Data rows
                for (int row = 1; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell dataCell = cells[row, col];
                        string cellText = GetCellStringValue(dataCell);
                        mdBuilder.Append("| ").Append(EscapeMarkdown(cellText)).Append(' ');
                    }
                    mdBuilder.AppendLine("|");
                }

                // Write markdown to file
                File.WriteAllText(outputPath, mdBuilder.ToString());
                Console.WriteLine($"Markdown table exported to '{outputPath}'.");
                Console.WriteLine();
                Console.WriteLine("=== Markdown Content ===");
                Console.WriteLine(mdBuilder.ToString());
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static string GetCellStringValue(Cell cell)
        {
            if (cell == null || cell.Type == CellValueType.IsNull)
                return string.Empty;

            // Use the cell's displayed string value (respecting formatting)
            return cell.StringValue ?? string.Empty;
        }

        // Updated to use TextAlignmentType (the correct enum for cell alignment)
        private static string GetMarkdownAlignmentMarker(TextAlignmentType alignment)
        {
            switch (alignment)
            {
                case TextAlignmentType.Center:
                    return ":---:";
                case TextAlignmentType.Right:
                    return "---:";
                case TextAlignmentType.Left:
                default:
                    return ":---";
            }
        }

        private static string EscapeMarkdown(string text)
        {
            if (string.IsNullOrEmpty(text))
                return string.Empty;

            // Simple escaping for pipe and backslash characters
            return text.Replace("\\", "\\\\").Replace("|", "\\|");
        }

        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Header row with bold font
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");
                cells["D1"].PutValue("Total");

                // Apply bold to header cells and set alignments
                for (int col = 0; col < 4; col++)
                {
                    Style style = cells[0, col].GetStyle();
                    style.Font.IsBold = true;

                    if (col == 0) style.HorizontalAlignment = TextAlignmentType.Left;
                    else if (col == 1) style.HorizontalAlignment = TextAlignmentType.Center;
                    else if (col == 2) style.HorizontalAlignment = TextAlignmentType.Right;
                    else style.HorizontalAlignment = TextAlignmentType.Center;

                    cells[0, col].SetStyle(style);
                }

                // Sample data
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["C2"].PutValue(0.5);
                cells["D2"].Formula = "=B2*C2";

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(5);
                cells["C3"].PutValue(0.3);
                cells["D3"].Formula = "=B3*C3";

                // Calculate formulas
                wb.CalculateFormula();

                // Save the workbook
                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
