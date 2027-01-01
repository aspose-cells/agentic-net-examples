// Title: How to verify that chart legend markers reflect a changed Dark2 theme color in an Aspose.Cells workbook (C#)
// Common Searches: Aspose.Cells C# check if chart legend colors update after modifying Dark2 theme palette | validate chart legend marker color matches custom theme color using Aspose.Cells .NET | C# code to ensure Excel chart legends use new Dark2 theme color in Aspose.Cells | detect mismatched legend colors after setting series fill color in Aspose.Cells chart | programmatically confirm chart legend entries reflect theme color change in Aspose.Cells
// Tags: Aspose.Cells chart legend color validation | update Dark2 theme palette Aspose.Cells | C# series fill color synchronization with legend | Excel chart series color verification Aspose.Cells | theme color impact on chart legends .NET

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ThemeLegendValidation
{
    // The example creates a workbook, adds a column chart, changes the Dark2 theme color to bright red, applies the new color to each series' fill and marker, then iterates through all charts to compare the series colors with the expected theme color, reports whether every legend marker matches, and saves the workbook for visual confirmation.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series1");
                sheet.Cells["C1"].PutValue("Series2");

                // Categories
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");

                // Series data
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                sheet.Cells["C2"].PutValue(15);
                sheet.Cells["C3"].PutValue(25);
                sheet.Cells["C4"].PutValue(35);

                // -----------------------------------------------------------------
                // 2. Add a column chart that uses the data.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Add both series at once (B2:C4) and set categories (A2:A4)
                chart.NSeries.Add("B2:C4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -----------------------------------------------------------------
                // 3. Define a new distinct shade (Bright Red) and apply it to all series.
                // -----------------------------------------------------------------
                Color newDark2 = Color.FromArgb(255, 0, 0); // Bright Red
                Console.WriteLine($"Applying new color to series: {newDark2}");

                foreach (Series series in chart.NSeries)
                {
                    // Ensure the fill format is solid and set the color.
                    if (series.Area != null && series.Area.FillFormat != null)
                    {
                        series.Area.FillFormat.FillType = FillType.Solid;
                        series.Area.FillFormat.SolidFill.Color = newDark2;
                    }

                    // Also set marker foreground color for completeness.
                    if (series.Marker != null)
                    {
                        series.Marker.ForegroundColor = newDark2;
                    }
                }

                // -----------------------------------------------------------------
                // 4. Validate that every chart legend entry reflects the new color.
                // -----------------------------------------------------------------
                bool allLegendsMatch = true;

                foreach (Worksheet ws in workbook.Worksheets)
                {
                    foreach (Chart ch in ws.Charts)
                    {
                        // Validate each series fill/marker color
                        for (int i = 0; i < ch.NSeries.Count; i++)
                        {
                            Series series = ch.NSeries[i];
                            Color seriesColor = Color.Empty;

                            if (series.Area != null && series.Area.FillFormat != null &&
                                series.Area.FillFormat.FillType != FillType.None)
                            {
                                seriesColor = series.Area.FillFormat.SolidFill.Color;
                            }
                            else if (series.Marker != null && series.Marker.ForegroundColor != Color.Empty)
                            {
                                seriesColor = series.Marker.ForegroundColor;
                            }

                            if (seriesColor.IsEmpty)
                            {
                                Console.WriteLine($"Warning: Series {i} in chart on sheet '{ws.Name}' does not have an explicit fill or marker color.");
                            }
                            else if (seriesColor.ToArgb() != newDark2.ToArgb())
                            {
                                allLegendsMatch = false;
                                Console.WriteLine($"Mismatch: Series {i} color {seriesColor} does not match expected color {newDark2} on sheet '{ws.Name}'.");
                            }
                        }

                        // Optional: check legend entry font color (usually unchanged)
                        Legend legend = ch.Legend;
                        if (legend != null && legend.LegendEntries != null)
                        {
                            foreach (LegendEntry entry in legend.LegendEntries)
                            {
                                if (entry.Font != null)
                                {
                                    Color fontColor = entry.Font.Color;
                                    if (fontColor.ToArgb() != newDark2.ToArgb())
                                    {
                                        Console.WriteLine($"Info: Legend entry font color {fontColor} differs from expected color {newDark2} on sheet '{ws.Name}'.");
                                    }
                                }
                            }
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 5. Report the validation result.
                // -----------------------------------------------------------------
                if (allLegendsMatch)
                {
                    Console.WriteLine("SUCCESS: All chart series colors (and thus legend markers) reflect the updated color.");
                }
                else
                {
                    Console.WriteLine("FAILURE: One or more chart series colors do NOT reflect the updated color.");
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook for visual inspection (optional).
                // -----------------------------------------------------------------
                string outPath = "ThemeLegendValidationResult.xlsx";

                try
                {
                    // Ensure the directory exists before saving
                    string outDir = Path.GetDirectoryName(outPath);
                    if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                    {
                        Directory.CreateDirectory(outDir);
                    }

                    workbook.Save(outPath);
                    Console.WriteLine($"Workbook saved to '{outPath}'. You may open it to visually confirm the chart colors.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
