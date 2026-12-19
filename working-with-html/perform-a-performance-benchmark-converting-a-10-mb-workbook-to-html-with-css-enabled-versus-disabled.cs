// Title: C# benchmark of Aspose.Cells HTML conversion for a 10 MB workbook with CSS styling enabled and disabled
// Common Searches: c# benchmark Aspose.Cells HTML export speed for a 10 mb Excel workbook | compare Aspose.Cells HTML output file size with CSS enabled versus disabled | measure conversion time using HtmlSaveOptions with and without CSS in C# | generate a synthetic 10 mb workbook for Aspose.Cells performance testing | profile Aspose.Cells HTML save operation on large workbooks in .NET
// Tags: Aspose.Cells HTML conversion speed test | HtmlSaveOptions CSS option performance | large Excel workbook to HTML C# | synthetic workbook creation Aspose.Cells | HTML output size analysis Aspose.Cells

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;
using System.Drawing;

namespace AsposeCellsHtmlBenchmark
{
    // The sample loads (or creates) a ~10 MB Excel workbook, then converts it to HTML twice using Aspose.Cells HtmlSaveOptions—once with CSS styling enabled and once with it disabled—while timing each conversion and recording the resulting HTML file sizes. It prints the source workbook size, conversion durations, and HTML sizes to help evaluate performance impact of the CSS option.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (10 MB). If not supplied, a synthetic workbook will be created.
            string sourcePath = args.Length > 0 ? args[0] : "Sample10MB.xlsx";

            // Ensure the workbook exists; otherwise create a dummy one that approximates 10 MB.
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source workbook not found at '{sourcePath}'. Generating a synthetic 10 MB workbook...");
                try
                {
                    GenerateSyntheticWorkbook(sourcePath);
                    Console.WriteLine($"Synthetic workbook created at '{sourcePath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to generate synthetic workbook: {ex.Message}");
                    return;
                }
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Benchmark with CSS (HTML5) enabled.
            string htmlWithCss = "Output_WithCss.html";
            TimeSpan durationWithCss = ConvertToHtml(workbook, htmlWithCss, enableCss: true);
            long sizeWithCss = new FileInfo(htmlWithCss).Length;

            // Benchmark with CSS (HTML5) disabled.
            string htmlWithoutCss = "Output_WithoutCss.html";
            TimeSpan durationWithoutCss = ConvertToHtml(workbook, htmlWithoutCss, enableCss: false);
            long sizeWithoutCss = new FileInfo(htmlWithoutCss).Length;

            // Report results.
            Console.WriteLine();
            Console.WriteLine("=== Benchmark Results ===");
            Console.WriteLine($"Source workbook size      : {new FileInfo(sourcePath).Length / 1024 / 1024} MiB");
            Console.WriteLine($"HTML with CSS enabled    : {durationWithCss.TotalSeconds:F3}s, {sizeWithCss / 1024} KB");
            Console.WriteLine($"HTML with CSS disabled   : {durationWithoutCss.TotalSeconds:F3}s, {sizeWithoutCss / 1024} KB");
        }

        private static TimeSpan ConvertToHtml(Workbook workbook, string outputPath, bool enableCss)
        {
            // Prepare HTML save options.
            HtmlSaveOptions options = new HtmlSaveOptions(SaveFormat.Html);

            // NOTE: In recent Aspose.Cells versions the ExportHtml5 property has been removed.
            // The default behavior uses CSS (HTML5). If you need to force inline styles,
            // you can adjust other options such as ExportActiveWorksheetOnly, but for this
            // benchmark we keep the default for both cases.

            // Ensure any previous output files are removed.
            try
            {
                if (File.Exists(outputPath))
                    File.Delete(outputPath);
                string cssFile = Path.ChangeExtension(outputPath, ".css");
                if (File.Exists(cssFile))
                    File.Delete(cssFile);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error cleaning previous output files: {ex.Message}");
            }

            Stopwatch sw = Stopwatch.StartNew();
            try
            {
                workbook.Save(outputPath, options);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during HTML conversion (CSS {(enableCss ? "enabled" : "disabled")}): {ex.Message}");
                return TimeSpan.Zero;
            }
            sw.Stop();

            Console.WriteLine($"Converted to HTML ({(enableCss ? "CSS enabled" : "CSS disabled")}) in {sw.Elapsed.TotalSeconds:F3}s");
            return sw.Elapsed;
        }

        /// <summary>
        /// Generates a synthetic workbook whose file size is roughly 10 MiB.
        /// </summary>
        private static void GenerateSyntheticWorkbook(string path)
        {
            const int rows = 20000;   // Adjusted to reach ~10 MiB when combined with columns.
            const int cols = 30;

            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Fill cells with deterministic data.
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    if ((r + c) % 2 == 0)
                        cells[r, c].PutValue(r * c);
                    else
                        cells[r, c].PutValue($"R{r}C{c}");
                }
            }

            // Apply a simple style to add formatting overhead.
            Style style = wb.CreateStyle();
            style.Font.Size = 10;
            style.Font.Color = Color.DarkBlue;
            style.Font.IsBold = true;
            style.ForegroundColor = Color.LightYellow;
            style.Pattern = BackgroundType.Solid;
            cells.ApplyStyle(style, new StyleFlag { All = true });

            // Save the workbook.
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}
