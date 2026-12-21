// Title: C# benchmark for exporting only the active worksheet to HTML with Aspose.Cells ExportActiveWorksheetOnly
// Common Searches: how to measure Aspose.Cells HTML export time for a single worksheet in C# | C# benchmark ExportActiveWorksheetOnly performance with Aspose.Cells | average milliseconds for active sheet to HTML conversion using Aspose.Cells | Aspose.Cells ExportActiveWorksheetOnly speed test code example | timing workbook.Save to HTML for one sheet with Aspose.Cells
// Tags: Aspose.Cells HTMLSaveOptions active worksheet export | single sheet HTML conversion performance C# | ExportActiveWorksheetOnly speed analysis | Workbook.Save HTML timing measurement | Aspose.Cells single sheet export performance

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsBenchmark
{
    // The sample loads a workbook, activates the first worksheet, configures HtmlSaveOptions with ExportActiveWorksheetOnly=true, runs a warm‑up export, then repeatedly saves the workbook to HTML while deleting the output file each iteration. Stopwatch records each run, and the program reports the average time in milliseconds required to export only the active worksheet to HTML.
    class Program
    {
        // Path to the source workbook (ensure this file exists in the executable directory)
        private const string SourceWorkbookPath = "sample.xlsx";

        // Path to the output HTML file (will be overwritten each iteration)
        private const string OutputHtmlPath = "output.html";

        // Number of iterations for the benchmark
        private const int Iterations = 5;

        static void Main(string[] args)
        {
            // Validate source file
            if (!File.Exists(SourceWorkbookPath))
            {
                Console.WriteLine($"Error: Source workbook \"{SourceWorkbookPath}\" not found.");
                return;
            }

            Workbook workbook;
            try
            {
                // Load the workbook once (the same instance will be reused for each iteration)
                workbook = new Workbook(SourceWorkbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Ensure there is at least one worksheet and set the first as active
            if (workbook.Worksheets.Count == 0)
            {
                Console.WriteLine("The workbook contains no worksheets.");
                return;
            }
            workbook.Worksheets.ActiveSheetIndex = 0;

            // Prepare HtmlSaveOptions with ExportActiveWorksheetOnly = true
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportActiveWorksheetOnly = true
                // Other options can be set here if needed
            };

            // Warm‑up run (helps JIT compilation before timing)
            try
            {
                workbook.Save(OutputHtmlPath, htmlOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warm‑up export failed: {ex.Message}");
                return;
            }

            // Benchmark loop
            long totalMilliseconds = 0;
            for (int i = 0; i < Iterations; i++)
            {
                // Reset the output file to avoid any caching side‑effects
                if (File.Exists(OutputHtmlPath))
                {
                    try { File.Delete(OutputHtmlPath); } catch { /* ignore */ }
                }

                Stopwatch sw = Stopwatch.StartNew();
                try
                {
                    // Export only the active worksheet to HTML
                    workbook.Save(OutputHtmlPath, htmlOptions);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Iteration {i + 1} failed: {ex.Message}");
                    return;
                }
                sw.Stop();

                long elapsedMs = sw.ElapsedMilliseconds;
                totalMilliseconds += elapsedMs;
                Console.WriteLine($"Iteration {i + 1}: {elapsedMs} ms");
            }

            double averageMs = totalMilliseconds / (double)Iterations;
            Console.WriteLine();
            Console.WriteLine($"Benchmark completed over {Iterations} iterations.");
            Console.WriteLine($"Average time for single‑sheet export (ExportActiveWorksheetOnly = true): {averageMs:F2} ms");

            // Optional clean‑up of the generated file
            // if (File.Exists(OutputHtmlPath)) File.Delete(OutputHtmlPath);
        }
    }
}
