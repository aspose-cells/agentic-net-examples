using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsRichTextSerialization
{
    // DTO for font information
    public class FontDto
    {
        public string Name { get; set; } = string.Empty;
        public double Size { get; set; }
        public string Color { get; set; } = string.Empty; // ARGB hex string
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public bool Underline { get; set; }
    }

    // DTO for a rich‑text portion
    public class RichTextPortionDto
    {
        public string Text { get; set; } = string.Empty;
        public FontDto Font { get; set; } = new FontDto();
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                const string inputPath = "Input.xlsx";
                const string outputPath = "RichTextPortions.json";

                // Ensure the input workbook exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet and cell A1
                Worksheet sheet = workbook.Worksheets[0];
                Cell cell = sheet.Cells["A1"];

                // Retrieve the cell's style font (covers the whole‑cell scenario)
                Font font = cell.GetStyle().Font;

                // Prepare a list to hold serializable portions
                List<RichTextPortionDto> portions = new List<RichTextPortionDto>();

                // Build DTO for the single portion
                FontDto fontDto = new FontDto
                {
                    Name = font.Name,
                    Size = font.Size,
                    Color = $"#{font.Color.ToArgb():X8}", // store as ARGB hex
                    Bold = font.IsBold,
                    Italic = font.IsItalic,
                    Underline = font.Underline != FontUnderlineType.None
                };

                RichTextPortionDto portionDto = new RichTextPortionDto
                {
                    Text = cell.StringValue ?? string.Empty,
                    Font = fontDto
                };

                portions.Add(portionDto);

                // Serialize the list to JSON
                JsonSerializerOptions options = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(portions, options);

                // Write JSON to file (ensure directory exists)
                try
                {
                    File.WriteAllText(outputPath, json);
                    Console.WriteLine($"Rich‑text portions serialized to {outputPath}");
                }
                catch (Exception writeEx)
                {
                    Console.WriteLine($"Failed to write output file: {writeEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}