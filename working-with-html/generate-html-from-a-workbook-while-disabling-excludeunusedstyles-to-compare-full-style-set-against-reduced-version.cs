// Title: Export an Excel workbook to HTML with full style set and with unused styles excluded using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML keep all cell styles | how to set ExcludeUnusedStyles false in HtmlSaveOptions Aspose.Cells | compare HTML file size with and without unused styles using Aspose.Cells | C# example of HtmlSaveOptions ExcludeUnusedStyles true | generate HTML from Excel and remove unused CSS classes with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExcludeUnusedStyles | export Excel workbook to HTML with full style set | remove unused CSS styles from HTML export | C# compare HTML output sizes Aspose.Cells | create sample styled workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsHtmlExport
{
    // The sample loads or creates an Excel workbook, applies distinct column styles, then saves the workbook to HTML twice—once with ExcludeUnusedStyles set to false to retain every style, and once with it set to true to omit unused styles—finally reporting the file sizes and percentage reduction.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the generated files
            const string workbookPath = "SampleWorkbook.xlsx";
            const string fullHtmlPath = "FullStyles.html";
            const string reducedHtmlPath = "ReducedStyles.html";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook (or load an existing one if it exists)
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    Console.WriteLine($"Loading existing workbook from \"{workbookPath}\".");
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    Console.WriteLine("Creating a new workbook with styled data.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate some data
                    for (int row = 0; row < 10; row++)
                    {
                        for (int col = 0; col < 5; col++)
                        {
                            Cell cell = cells[row, col];
                            cell.PutValue($"R{row + 1}C{col + 1}");

                            // Apply a distinct style per column to generate many styles
                            Style style = workbook.CreateStyle();
                            style.Font.Name = "Arial";
                            style.Font.Size = 10 + col;
                            style.Font.IsBold = (col % 2 == 0);
                            style.ForegroundColor = GetColorByIndex(col);
                            style.Pattern = BackgroundType.Solid;
                            cell.SetStyle(style);
                        }
                    }

                    // Save the workbook for reference
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Sample workbook saved to \"{workbookPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Export HTML with all styles (ExcludeUnusedStyles = false)
                // -----------------------------------------------------------------
                HtmlSaveOptions fullStyleOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Keep every style that exists in the workbook, even if not used
                    ExcludeUnusedStyles = false,
                    // Optional: make the output easier to read
                    ExportGridLines = true,
                    ExportHeadings = true,
                    ExportImagesAsBase64 = true
                };

                workbook.Save(fullHtmlPath, fullStyleOptions);
                Console.WriteLine($"HTML with full style set saved to \"{fullHtmlPath}\".");

                // -----------------------------------------------------------------
                // 3. Export HTML with unused styles removed (ExcludeUnusedStyles = true)
                // -----------------------------------------------------------------
                HtmlSaveOptions reducedStyleOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Remove styles that are not referenced by any cell
                    ExcludeUnusedStyles = true,
                    ExportGridLines = true,
                    ExportHeadings = true,
                    ExportImagesAsBase64 = true
                };

                workbook.Save(reducedHtmlPath, reducedStyleOptions);
                Console.WriteLine($"HTML with reduced style set saved to \"{reducedHtmlPath}\".");

                // -----------------------------------------------------------------
                // 4. Simple comparison output (file sizes)
                // -----------------------------------------------------------------
                long fullSize = new FileInfo(fullHtmlPath).Length;
                long reducedSize = new FileInfo(reducedHtmlPath).Length;

                Console.WriteLine();
                Console.WriteLine("=== Comparison Summary ===");
                Console.WriteLine($"Full style HTML size   : {fullSize:N0} bytes");
                Console.WriteLine($"Reduced style HTML size: {reducedSize:N0} bytes");
                Console.WriteLine($"Size reduction: {(fullSize - reducedSize) * 100.0 / fullSize:0.##}%");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static System.Drawing.Color GetColorByIndex(int index)
        {
            // Cycle through a small set of colors
            System.Drawing.Color[] palette = new[]
            {
                System.Drawing.Color.LightCoral,
                System.Drawing.Color.LightSeaGreen,
                System.Drawing.Color.LightSkyBlue,
                System.Drawing.Color.LightGoldenrodYellow,
                System.Drawing.Color.LightPink
            };
            return palette[index % palette.Length];
        }
    }
}
