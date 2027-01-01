using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ChartCombinationVerifier
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Define source workbook file paths.
            //    Adjust the paths as needed or pass them via command‑line args.
            // -----------------------------------------------------------------
            List<string> sourceFiles = new List<string>
            {
                "source1.xlsx",
                "source2.xlsx",
                "source3.xlsx"
            };

            // If file names are supplied via command line, use them instead.
            if (args.Length > 0)
            {
                sourceFiles = new List<string>(args);
            }

            // Validate that all source files exist.
            foreach (string file in sourceFiles)
            {
                if (!File.Exists(file))
                {
                    Console.WriteLine($"Error: Source file \"{file}\" does not exist.");
                    return;
                }
            }

            // -----------------------------------------------------------------
            // 2. Load each source workbook and count its charts.
            // -----------------------------------------------------------------
            List<Workbook> sourceWorkbooks = new List<Workbook>();
            int totalSourceChartCount = 0;

            try
            {
                foreach (string file in sourceFiles)
                {
                    Workbook wb = new Workbook(file);
                    sourceWorkbooks.Add(wb);

                    foreach (Worksheet ws in wb.Worksheets)
                    {
                        int chartCount = ws.Charts.Count;
                        totalSourceChartCount += chartCount;
                        Console.WriteLine($"Loaded \"{file}\": Worksheet \"{ws.Name}\" contains {chartCount} chart(s).");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading source workbooks: {ex.Message}");
                return;
            }

            Console.WriteLine($"\nTotal charts across all source workbooks: {totalSourceChartCount}\n");

            // -----------------------------------------------------------------
            // 3. Combine the workbooks into a single workbook.
            //    We create an empty workbook and copy each worksheet (with its
            //    drawings, including charts) into it.
            // -----------------------------------------------------------------
            Workbook combinedWorkbook = new Workbook();

            // Remove the default empty sheet that Aspose.Cells creates.
            combinedWorkbook.Worksheets.RemoveAt(0);

            try
            {
                foreach (Workbook srcWb in sourceWorkbooks)
                {
                    foreach (Worksheet srcWs in srcWb.Worksheets)
                    {
                        // AddCopy copies the worksheet together with its drawings,
                        // formulas, formatting, and charts. Use worksheet name overload.
                        combinedWorkbook.Worksheets.AddCopy(srcWs.Name);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook combination: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Count charts in the combined workbook.
            // -----------------------------------------------------------------
            int combinedChartCount = 0;
            foreach (Worksheet ws in combinedWorkbook.Worksheets)
            {
                int chartCount = ws.Charts.Count;
                combinedChartCount += chartCount;
                Console.WriteLine($"Combined workbook: Worksheet \"{ws.Name}\" contains {chartCount} chart(s).");
            }

            Console.WriteLine($"\nTotal charts in combined workbook: {combinedChartCount}\n");

            // -----------------------------------------------------------------
            // 5. Verify that the chart counts match.
            // -----------------------------------------------------------------
            if (totalSourceChartCount == combinedChartCount)
            {
                Console.WriteLine("SUCCESS: All charts from source workbooks are present in the combined workbook.");
            }
            else
            {
                Console.WriteLine("FAILURE: Chart count mismatch.");
                Console.WriteLine($"  Expected (sum of sources): {totalSourceChartCount}");
                Console.WriteLine($"  Found in combined workbook: {combinedChartCount}");
            }

            // -----------------------------------------------------------------
            // 6. Save the combined workbook for visual inspection.
            // -----------------------------------------------------------------
            string outputPath = "CombinedWorkbook.xlsx";
            try
            {
                combinedWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nCombined workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving combined workbook: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 7. Clean up (dispose) the workbooks.
            // -----------------------------------------------------------------
            foreach (Workbook wb in sourceWorkbooks)
            {
                wb.Dispose();
            }
            combinedWorkbook.Dispose();
        }
    }
}