// Title: C# – Load Sparkline Settings from JSON and Build a Sparkline Group with Aspose.Cells
// Common Searches: how to read sparkline configuration from a JSON file using Aspose.Cells in C# | create sparkline group from JSON-defined range and colors with Aspose.Cells | convert HTML color strings to CellsColor for sparkline styling in Aspose.Cells | parse Excel cell address range to CellArea object in Aspose.Cells C# | populate sample data automatically for sparkline data range in Aspose.Cells
// Tags: json deserialization to SparklineConfig Aspose.Cells | add sparkline group from JSON settings C# | cell range string to CellArea conversion Aspose.Cells | custom sparkline colors from HTML string Aspose.Cells | auto populate numeric data for sparkline range C#

using System;
using System.IO;
using System.Drawing;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineFromJsonDemo
{
    // POCO matching the JSON structure.
    // The example reads a JSON file containing sparkline configuration, deserializes it into a SparklineConfig POCO, creates a new Workbook, automatically fills sample numeric data if the referenced range is empty, converts the destination range string to a CellArea, adds a sparkline group with the specified type and orientation, applies visual options and custom colors defined in the JSON, and saves the workbook as an XLSX file using Aspose.Cells for .NET.
    public class SparklineConfig
    {
        public int SparklineType { get; set; }
        public string DataRange { get; set; } = string.Empty;
        public string DestinationRange { get; set; } = string.Empty;
        public bool IsVertical { get; set; } = false;

        public bool ShowFirstPoint { get; set; } = false;
        public bool ShowHighPoint { get; set; } = false;
        public bool ShowLowPoint { get; set; } = false;
        public bool ShowNegativePoints { get; set; } = false;
        public bool ShowMarkers { get; set; } = false;

        public string SeriesColor { get; set; } = string.Empty;
        public string HighPointColor { get; set; } = string.Empty;
        public string LowPointColor { get; set; } = string.Empty;
        public string NegativePointsColor { get; set; } = string.Empty;
        public string MarkersColor { get; set; } = string.Empty;

        public double LineWeight { get; set; } = 1.0;
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string jsonFilePath = "sparklineConfig.json";
            const string outputFilePath = "output_sparkline.xlsx";

            try
            {
                // Verify JSON file existence
                if (!File.Exists(jsonFilePath))
                {
                    Console.WriteLine($"Error: JSON configuration file not found at '{jsonFilePath}'.");
                    return;
                }

                // Read JSON content
                string jsonContent = File.ReadAllText(jsonFilePath);

                // Deserialize using System.Text.Json
                SparklineConfig? config = JsonSerializer.Deserialize<SparklineConfig>(jsonContent);
                if (config == null)
                {
                    Console.WriteLine("Error: Failed to deserialize JSON configuration.");
                    return;
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data if needed
                PopulateSampleDataIfNeeded(sheet, config.DataRange);

                // Parse the destination range into a CellArea
                CellArea destArea = ParseCellArea(config.DestinationRange);

                // Convert integer to SparklineType enum
                SparklineType sparklineType = (SparklineType)config.SparklineType;

                // Add the sparkline group
                int groupIndex = sheet.SparklineGroups.Add(
                    sparklineType,
                    config.DataRange,
                    config.IsVertical,
                    destArea);

                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Apply visual settings
                group.ShowFirstPoint = config.ShowFirstPoint;
                group.ShowHighPoint = config.ShowHighPoint;
                group.ShowLowPoint = config.ShowLowPoint;
                group.ShowNegativePoints = config.ShowNegativePoints;
                group.ShowMarkers = config.ShowMarkers;
                group.LineWeight = config.LineWeight;

                // Helper to convert HTML color string to CellsColor
                CellsColor? GetCellsColor(string htmlColor)
                {
                    if (string.IsNullOrWhiteSpace(htmlColor))
                        return null;

                    Color sysColor = ColorTranslator.FromHtml(htmlColor);
                    CellsColor cellsColor = workbook.CreateCellsColor();
                    cellsColor.Color = sysColor;
                    return cellsColor;
                }

                // Apply colors if provided
                if (!string.IsNullOrWhiteSpace(config.SeriesColor))
                    group.SeriesColor = GetCellsColor(config.SeriesColor);
                if (!string.IsNullOrWhiteSpace(config.HighPointColor))
                    group.HighPointColor = GetCellsColor(config.HighPointColor);
                if (!string.IsNullOrWhiteSpace(config.LowPointColor))
                    group.LowPointColor = GetCellsColor(config.LowPointColor);
                if (!string.IsNullOrWhiteSpace(config.NegativePointsColor))
                    group.NegativePointsColor = GetCellsColor(config.NegativePointsColor);
                if (!string.IsNullOrWhiteSpace(config.MarkersColor))
                    group.MarkersColor = GetCellsColor(config.MarkersColor);

                // Save the workbook
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        // Parses a range string like "F1:F4" into a CellArea.
        private static CellArea ParseCellArea(string range)
        {
            if (string.IsNullOrWhiteSpace(range))
                throw new ArgumentException("DestinationRange cannot be null or empty.");

            string[] parts = range.Split(':');
            if (parts.Length != 2)
                throw new FormatException($"DestinationRange '{range}' is not in the expected 'StartCell:EndCell' format.");

            return CellArea.CreateCellArea(parts[0].Trim(), parts[1].Trim());
        }

        // Populates simple numeric data if the referenced data range is empty.
        private static void PopulateSampleDataIfNeeded(Worksheet sheet, string dataRange)
        {
            if (string.IsNullOrWhiteSpace(dataRange))
                return;

            // Parse the data range to a CellArea
            CellArea area = ParseCellArea(dataRange);
            Cells cells = sheet.Cells;

            // If the top‑left cell is empty, fill the whole area with incremental numbers.
            if (cells[area.StartRow, area.StartColumn].Value == null)
            {
                int value = 1;
                for (int row = area.StartRow; row <= area.EndRow; row++)
                {
                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                    {
                        cells[row, col].PutValue(value++);
                    }
                }
            }
        }
    }
}
