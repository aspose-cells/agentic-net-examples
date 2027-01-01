// Title: Reapply Rich‑Text Font Styles from a JSON File to an Excel Cell with Aspose.Cells in C#
// Common Searches: C# example for loading a JSON file of rich‑text segments and applying them to a specific Excel cell using Aspose.Cells | how to use Aspose.Cells Cell.Characters to set font color, size and underline from JSON data | deserialize rich‑text formatting information from JSON and update cell A1 in an existing workbook with Aspose.Cells | apply bold, italic and custom font to parts of a cell text based on JSON in Aspose.Cells for .NET | read rich‑text JSON and reapply character‑level formatting to an Excel worksheet programmatically
// Tags: Aspose.Cells cell characters font formatting | JSON driven rich‑text reapplication Excel | C# deserialize rich‑text segments Aspose.Cells | apply character range styling workbook | load workbook set font properties from JSON

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;   // For FontUnderlineType

namespace RichTextJsonReapply
{
    // Model that matches the structure of the exported JSON for rich‑text segments.
    // The sample reads a JSON file that defines rich‑text segments (start index, length, font name, size, color, bold, italic, underline), loads an existing workbook (or creates a placeholder), retrieves the target cell, validates the text length, and uses Cell.Characters with FontSetting to apply each segment's font properties. The workbook is then saved with the updated rich‑text formatting.
    public class RichTextSegment
    {
        public int Start { get; set; }          // Zero‑based start index within the cell text
        public int Length { get; set; }         // Number of characters the formatting applies to
        public string FontName { get; set; } = string.Empty;    // Font family name
        public double FontSize { get; set; }    // Font size in points
        public string Color { get; set; } = string.Empty;       // HTML hex color (e.g. "#FF0000")
        public bool IsBold { get; set; }
        public bool IsItalic { get; set; }
        public bool IsUnderline { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed.
            const string jsonPath = "richtext.json";
            const string workbookPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Validate JSON file existence.
            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"Error: JSON file \"{jsonPath}\" not found.");
                return;
            }

            // Load and deserialize the JSON.
            List<RichTextSegment> segments;
            try
            {
                string jsonContent = File.ReadAllText(jsonPath);
                segments = JsonSerializer.Deserialize<List<RichTextSegment>>(jsonContent,
                    new JsonSerializerOptions { PropertyNameCaseInsensitive = true });
                if (segments == null || segments.Count == 0)
                {
                    Console.WriteLine("Error: JSON does not contain any rich‑text segments.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error deserializing JSON: {ex.Message}");
                return;
            }

            // Load the workbook that contains the target cell.
            Workbook workbook;
            try
            {
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    // If the workbook does not exist, create a new one with a placeholder text.
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Cells["A1"].PutValue("Placeholder text for rich‑text re‑application.");
                    Console.WriteLine($"Info: Workbook \"{workbookPath}\" not found – created a new workbook with placeholder text.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Target cell – change as required.
            const string targetCellName = "A1";
            Worksheet worksheet = workbook.Worksheets[0];
            Cell targetCell = worksheet.Cells[targetCellName];

            // Ensure the cell already contains text long enough for the formatting ranges.
            string cellText = targetCell.StringValue;
            if (string.IsNullOrEmpty(cellText))
            {
                Console.WriteLine($"Error: Cell {targetCellName} is empty. Populate it before applying rich‑text.");
                return;
            }

            // Apply each rich‑text segment.
            foreach (var seg in segments)
            {
                // Guard against out‑of‑range indices.
                if (seg.Start < 0 || seg.Length <= 0 || seg.Start + seg.Length > cellText.Length)
                {
                    Console.WriteLine($"Warning: Segment [{seg.Start}, {seg.Length}] is out of range for cell text length {cellText.Length}. Skipping.");
                    continue;
                }

                try
                {
                    // Retrieve the FontSetting for the specified character range.
                    // Cell.Characters(start, length) returns a FontSetting object.
                    FontSetting fontSetting = targetCell.Characters(seg.Start, seg.Length);

                    // Apply font properties.
                    if (!string.IsNullOrEmpty(seg.FontName))
                        fontSetting.Font.Name = seg.FontName;

                    if (seg.FontSize > 0)
                        fontSetting.Font.Size = (int)seg.FontSize;   // Cast to int for compatibility with older API versions

                    if (!string.IsNullOrEmpty(seg.Color))
                    {
                        try
                        {
                            fontSetting.Font.Color = ColorTranslator.FromHtml(seg.Color);
                        }
                        catch
                        {
                            Console.WriteLine($"Warning: Invalid color \"{seg.Color}\" – using default.");
                        }
                    }

                    fontSetting.Font.IsBold = seg.IsBold;
                    fontSetting.Font.IsItalic = seg.IsItalic;
                    fontSetting.Font.Underline = seg.IsUnderline ? FontUnderlineType.Single : FontUnderlineType.None;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error applying segment starting at {seg.Start}: {ex.Message}");
                }
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Success: Rich‑text re‑applied and workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
