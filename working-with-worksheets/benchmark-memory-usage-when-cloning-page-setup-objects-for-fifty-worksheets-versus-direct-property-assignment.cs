using System;
using Aspose.Cells;

namespace PageSetupMemoryBenchmark
{
    class Program
    {
        // Number of worksheets to test
        private const int WorksheetCount = 50;

        static void Main(string[] args)
        {
            try
            {
                // Ensure any previous allocations are cleared
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                Console.WriteLine("=== Aspose.Cells PageSetup Memory Benchmark ===");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // 1. Prepare a source PageSetup with representative settings
                // -----------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                PageSetup sourceSetup = sourceSheet.PageSetup;

                // Set a variety of properties
                sourceSetup.Orientation = PageOrientationType.Landscape;
                sourceSetup.PaperSize = PaperSizeType.PaperA4;
                sourceSetup.Zoom = 90;
                sourceSetup.LeftMargin = 0.5;
                sourceSetup.RightMargin = 0.5;
                sourceSetup.TopMargin = 0.5;
                sourceSetup.BottomMargin = 0.5;
                // Header/Footer are set via SetHeader/SetFooter methods
                sourceSetup.SetHeader(0, "&\"Arial,Bold\"&12 Page &P of &N");
                sourceSetup.SetFooter(0, "&\"Arial\"&12 Generated on &D");

                // -----------------------------------------------------------------
                // 2. Benchmark cloning via PageSetup.Copy(...)
                // -----------------------------------------------------------------
                long cloneMemory = BenchmarkClonePageSetup(sourceSetup);
                Console.WriteLine($"Memory after cloning (Copy) for {WorksheetCount} sheets: {FormatBytes(cloneMemory)}");

                // -----------------------------------------------------------------
                // 3. Benchmark direct property assignment
                // -----------------------------------------------------------------
                long directMemory = BenchmarkDirectAssignment();
                Console.WriteLine($"Memory after direct assignment for {WorksheetCount} sheets: {FormatBytes(directMemory)}");

                // -----------------------------------------------------------------
                // 4. Show difference
                // -----------------------------------------------------------------
                long diff = directMemory - cloneMemory;
                Console.WriteLine();
                Console.WriteLine($"Difference (Direct - Clone): {FormatBytes(diff)}");
                Console.WriteLine("Benchmark completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a workbook with WorksheetCount worksheets and copies the source PageSetup
        /// to each worksheet using PageSetup.Copy(source, copyOptions).
        /// Returns the amount of memory (in bytes) allocated after the operation.
        /// </summary>
        private static long BenchmarkClonePageSetup(PageSetup sourceSetup)
        {
            try
            {
                // Force a clean GC before measurement
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long before = GC.GetTotalMemory(true);

                // Create a new workbook and add the required number of worksheets
                using (Workbook wb = new Workbook())
                {
                    // Ensure we have exactly WorksheetCount worksheets
                    while (wb.Worksheets.Count < WorksheetCount)
                        wb.Worksheets.Add();

                    // Prepare copy options (default copies all settings)
                    CopyOptions copyOptions = new CopyOptions();

                    // Apply the cloned settings to each worksheet
                    foreach (Worksheet ws in wb.Worksheets)
                    {
                        ws.PageSetup.Copy(sourceSetup, copyOptions);
                    }
                }

                // Force a collection again to get a stable measurement
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long after = GC.GetTotalMemory(true);
                return after - before;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in BenchmarkClonePageSetup: {ex.Message}");
                return -1;
            }
        }

        /// <summary>
        /// Creates a workbook with WorksheetCount worksheets and sets the same page setup
        /// properties on each worksheet by assigning them one‑by‑one.
        /// Returns the amount of memory (in bytes) allocated after the operation.
        /// </summary>
        private static long BenchmarkDirectAssignment()
        {
            try
            {
                // Force a clean GC before measurement
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long before = GC.GetTotalMemory(true);

                // Create a new workbook and add the required number of worksheets
                using (Workbook wb = new Workbook())
                {
                    // Ensure we have exactly WorksheetCount worksheets
                    while (wb.Worksheets.Count < WorksheetCount)
                        wb.Worksheets.Add();

                    // Apply the same settings directly
                    foreach (Worksheet ws in wb.Worksheets)
                    {
                        PageSetup ps = ws.PageSetup;
                        ps.Orientation = PageOrientationType.Landscape;
                        ps.PaperSize = PaperSizeType.PaperA4;
                        ps.Zoom = 90;
                        ps.LeftMargin = 0.5;
                        ps.RightMargin = 0.5;
                        ps.TopMargin = 0.5;
                        ps.BottomMargin = 0.5;
                        ps.SetHeader(0, "&\"Arial,Bold\"&12 Page &P of &N");
                        ps.SetFooter(0, "&\"Arial\"&12 Generated on &D");
                    }
                }

                // Force a collection again to get a stable measurement
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                long after = GC.GetTotalMemory(true);
                return after - before;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in BenchmarkDirectAssignment: {ex.Message}");
                return -1;
            }
        }

        /// <summary>
        /// Helper to format byte values into a human‑readable string.
        /// </summary>
        private static string FormatBytes(long bytes)
        {
            const double KB = 1024.0;
            const double MB = KB * 1024.0;
            const double GB = MB * 1024.0;

            if (bytes >= GB)
                return $"{bytes / GB:F2} GB";
            if (bytes >= MB)
                return $"{bytes / MB:F2} MB";
            if (bytes >= KB)
                return $"{bytes / KB:F2} KB";
            return $"{bytes} B";
        }
    }
}