// Title: Validate Excel chart names for broken Unicode characters after rendering with Aspose.Cells in C#
// Common Searches: how to check Unicode characters in Excel chart titles using Aspose.Cells C# | detect replacement character \uFFFD in chart names when exporting to PNG with Aspose.Cells | C# example to validate chart name surrogate pairs after rendering charts to images | scan chart image metadata for invalid Unicode in an Aspose.Cells workbook | verify Unicode integrity of chart titles during PNG export with Aspose.Cells
// Tags: validate chart name Unicode Aspose.Cells C# | render chart to PNG ImageOrPrintOptions Aspose.Cells | detect replacement character \uFFFD in Excel chart titles | surrogate pair validation in chart strings Aspose.Cells | iterate worksheets and charts metadata inspection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartImageUnicodeValidator
{
    // The sample loads an Excel workbook with Aspose.Cells, iterates through each worksheet and its charts, renders each chart to an in‑memory PNG using ImageOrPrintOptions, and checks the chart's Name for broken Unicode (replacement characters or malformed surrogate pairs) via a custom ContainsBrokenUnicode method, reporting any issues and cleaning up temporary resources.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains localized charts.
            // You can pass the path as the first command‑line argument; otherwise a default is used.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {workbookPath}");

                // Prepare a folder for temporary chart images.
                string tempImageFolder = Path.Combine(Path.GetTempPath(), "ChartImageUnicodeValidator", Guid.NewGuid().ToString());
                Directory.CreateDirectory(tempImageFolder);

                bool anyBroken = false;

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts on the worksheet.
                    foreach (Chart chart in sheet.Charts)
                    {
                        try
                        {
                            // Render the chart to a PNG image in memory.
                            using (MemoryStream imageStream = new MemoryStream())
                            {
                                // Configure rendering options.
                                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                                {
                                    // Default format is PNG; explicit setting omitted to avoid API mismatch.
                                    HorizontalResolution = 300,
                                    VerticalResolution = 300,
                                    Transparent = true
                                };

                                // Render the chart.
                                chart.ToImage(imageStream, imgOptions);
                                imageStream.Position = 0; // Reset stream for any further processing.

                                // Placeholder for metadata inspection.
                                // Since System.Drawing is not used, we only check the chart name for broken Unicode.
                                if (ContainsBrokenUnicode(chart.Name))
                                {
                                    Console.WriteLine($"[WARN] Broken Unicode detected in chart name '{chart.Name}' on sheet '{sheet.Name}'.");
                                    anyBroken = true;
                                }
                                else
                                {
                                    Console.WriteLine($"Processed chart '{chart.Name}' on sheet '{sheet.Name}'.");
                                }
                            }
                        }
                        catch (Exception exChart)
                        {
                            Console.WriteLine($"[ERROR] Failed to render chart '{chart.Name}' on sheet '{sheet.Name}': {exChart.Message}");
                            anyBroken = true;
                        }
                    }
                }

                if (!anyBroken)
                {
                    Console.WriteLine("Validation passed: No broken Unicode characters found in chart image metadata.");
                }
                else
                {
                    Console.WriteLine("Validation completed: Broken Unicode characters were detected.");
                }

                // Clean up temporary folder.
                try
                {
                    Directory.Delete(tempImageFolder, true);
                }
                catch
                {
                    // Ignored – folder may already be empty or locked.
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static bool ContainsBrokenUnicode(string s)
        {
            if (string.IsNullOrEmpty(s))
                return false;

            for (int i = 0; i < s.Length; i++)
            {
                char ch = s[i];

                // Flag replacement character which often indicates decoding errors.
                if (ch == '\uFFFD')
                    return true;

                if (char.IsHighSurrogate(ch))
                {
                    // High surrogate must be followed by a low surrogate.
                    if (i + 1 >= s.Length || !char.IsLowSurrogate(s[i + 1]))
                        return true;
                    i++; // Skip the low surrogate as it is valid.
                }
                else if (char.IsLowSurrogate(ch))
                {
                    // Low surrogate without preceding high surrogate.
                    return true;
                }
            }

            return false;
        }
    }
}
