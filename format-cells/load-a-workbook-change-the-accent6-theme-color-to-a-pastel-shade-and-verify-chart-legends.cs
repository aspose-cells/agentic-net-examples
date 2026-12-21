// Title: How to change the Accent6 theme color to a pastel shade and validate chart legends in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set Accent6 theme color to a custom pastel RGB value | C# iterate through all charts in a workbook and check legend visibility with Aspose.Cells | verify chart legend entries and background mode using Aspose.Cells .NET | load Excel file, modify theme colors, and save with Aspose.Cells in C# | Aspose.Cells example for updating theme accent colors and inspecting chart legends
// Tags: adjust theme accent color Aspose.Cells | apply pastel shade to workbook theme C# | enumerate chart legends Aspose.Cells | toggle chart legend visibility Aspose.Cells | save modified workbook Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsThemeAndChartVerification
{
    // Loads an existing Excel workbook, changes the Accent6 theme color to a light pastel shade, iterates through every worksheet to ensure each chart's legend is visible, logs each legend entry's background mode, and saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook (ensure the file exists)
                // ------------------------------------------------------------
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" was not found.");
                    return;
                }

                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine("Workbook loaded successfully.");

                // ------------------------------------------------------------
                // 2. Change the Accent6 theme color to a pastel shade
                // ------------------------------------------------------------
                Color pastelAccent6 = Color.FromArgb(255, 179, 179); // light pink
                Console.WriteLine($"Setting Accent6 theme color to pastel shade (RGB {pastelAccent6.R},{pastelAccent6.G},{pastelAccent6.B})...");
                workbook.SetThemeColor(ThemeColorType.Accent6, pastelAccent6);
                Console.WriteLine("Accent6 theme color updated.");

                // ------------------------------------------------------------
                // 3. Verify chart legends in the workbook
                // ------------------------------------------------------------
                Console.WriteLine("Verifying chart legends...");

                bool anyChartFound = false;
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.Charts.Count == 0)
                        continue; // No charts on this sheet

                    anyChartFound = true;
                    Console.WriteLine($"\nWorksheet \"{sheet.Name}\" contains {sheet.Charts.Count} chart(s).");

                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];
                        Console.WriteLine($"  Chart #{i + 1} (Type: {chart.Type})");

                        // Ensure the legend is visible
                        if (!chart.ShowLegend)
                        {
                            Console.WriteLine("    Legend is not visible. Enabling visibility for verification.");
                            chart.ShowLegend = true;
                        }

                        // Access legend entries
                        LegendEntryCollection entries = chart.Legend.LegendEntries;
                        if (entries == null || entries.Count == 0)
                        {
                            Console.WriteLine("    No legend entries found.");
                        }
                        else
                        {
                            Console.WriteLine($"    Legend contains {entries.Count} entr{(entries.Count == 1 ? "y" : "ies")}:");
                            for (int j = 0; j < entries.Count; j++)
                            {
                                LegendEntry entry = entries[j];
                                // Background mode (Opaque, Transparent, etc.)
                                BackgroundMode bgMode = entry.BackgroundMode;
                                Console.WriteLine($"      Entry {j + 1}: BackgroundMode={bgMode}");
                            }
                        }
                    }
                }

                if (!anyChartFound)
                {
                    Console.WriteLine("No charts were found in the workbook.");
                }

                // ------------------------------------------------------------
                // 4. Save the modified workbook
                // ------------------------------------------------------------
                Console.WriteLine($"\nSaving modified workbook to \"{outputPath}\"...");
                workbook.Save(outputPath);
                Console.WriteLine("Workbook saved successfully.");

                Console.WriteLine("\nProcess completed without errors.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
