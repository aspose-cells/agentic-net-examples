using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportWorksheetToMarkdown
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – path to the source Excel file.
        /// args[1] (optional) – path to the destination markdown file.
        /// </param>
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.md";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // use the first worksheet

                // Determine the used range
                int maxRow = worksheet.Cells.MaxDataRow;
                int maxCol = worksheet.Cells.MaxDataColumn;

                if (maxRow < 0 || maxCol < 0)
                {
                    Console.Error.WriteLine("Error: The worksheet appears to be empty.");
                    return;
                }

                // Build markdown
                StringBuilder mdBuilder = new StringBuilder();

                // ---------- Header row ----------
                // Collect header texts and alignment markers
                string[] headerTexts = new string[maxCol + 1];
                string[] alignMarkers = new string[maxCol + 1];

                for (int col = 0; col <= maxCol; col++)
                {
                    Cell headerCell = worksheet.Cells[0, col];
                    string rawText = headerCell.StringValue ?? string.Empty;

                    // Preserve bold formatting by wrapping with ** if the font is bold
                    Style headerStyle = headerCell.GetStyle();
                    bool isBold = headerStyle.Font.IsBold;
                    string formattedText = isBold ? $"**{EscapeMarkdown(rawText)}**" : EscapeMarkdown(rawText);
                    headerTexts[col] = formattedText;

                    // Determine alignment for markdown separator line
                    alignMarkers[col] = GetMarkdownAlignmentMarker(headerStyle);
                }

                // Write header line
                mdBuilder.Append("| ");
                mdBuilder.Append(string.Join(" | ", headerTexts));
                mdBuilder.AppendLine(" |");

                // Write separator line with alignment markers
                mdBuilder.Append("| ");
                mdBuilder.Append(string.Join(" | ", alignMarkers));
                mdBuilder.AppendLine(" |");

                // ---------- Data rows ----------
                for (int row = 1; row <= maxRow; row++)
                {
                    string[] rowValues = new string[maxCol + 1];
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = worksheet.Cells[row, col];
                        // Use the cell's displayed string value (respecting number formats)
                        string cellText = cell.StringValue ?? string.Empty;
                        rowValues[col] = EscapeMarkdown(cellText);
                    }

                    mdBuilder.Append("| ");
                    mdBuilder.Append(string.Join(" | ", rowValues));
                    mdBuilder.AppendLine(" |");
                }

                // Write markdown to file
                File.WriteAllText(outputPath, mdBuilder.ToString(), Encoding.UTF8);
                Console.WriteLine($"Markdown table successfully exported to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Returns the markdown alignment marker based on the cell's horizontal alignment.
        /// </summary>
        /// <param name="style">Cell style.</param>
        /// <returns>Alignment marker string (e.g., ":---", ":---:", "---:").</returns>
        private static string GetMarkdownAlignmentMarker(Style style)
        {
            // Default alignment is left
            string marker = ":---";

            if (style != null)
            {
                switch (style.HorizontalAlignment)
                {
                    case TextAlignmentType.Center:
                        marker = ":---:";
                        break;
                    case TextAlignmentType.Right:
                        marker = "---:";
                        break;
                    case TextAlignmentType.Left:
                    case TextAlignmentType.Justify:
                    default:
                        marker = ":---";
                        break;
                }
            }

            return marker;
        }

        /// <summary>
        /// Escapes markdown special characters in a cell value to avoid breaking the table.
        /// </summary>
        /// <param name="text">Raw cell text.</param>
        /// <returns>Escaped text.</returns>
        private static string EscapeMarkdown(string text)
        {
            if (string.IsNullOrEmpty(text))
                return string.Empty;

            // Escape pipe character and backslashes
            return text.Replace("\\", "\\\\").Replace("|", "\\|");
        }
    }
}