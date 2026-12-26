using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace MemoryLeakProfiler
{
    class Program
    {
        static void Main(string[] args)
        {
            // Ensure Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Create a new workbook (in memory, no file needed)
            using (Workbook workbook = new Workbook())
            {
                // Remove the default sheet and add 100 new worksheets
                workbook.Worksheets.Clear();
                const int sheetCount = 100;
                for (int i = 0; i < sheetCount; i++)
                {
                    workbook.Worksheets.Add($"Sheet{i + 1}");
                }

                // Warm up the GC and get a baseline memory measurement
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                long baseline = GC.GetTotalMemory(true);
                Console.WriteLine($"Baseline memory (bytes): {baseline:N0}");

                // Store memory usage after each FreezePanes call
                List<long> memoryAfterFreeze = new List<long>(sheetCount);

                // Freeze panes on each worksheet and record memory usage
                for (int i = 0; i < sheetCount; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];

                    // Populate a few cells to make the worksheet realistic
                    ws.Cells["A1"].PutValue($"Data in {ws.Name}");
                    ws.Cells["B2"].PutValue(i);
                    ws.Cells["C3"].PutValue(DateTime.Now);

                    // Freeze panes at cell C3 (row 3, column 3)
                    // The overload FreezePanes(string cellName, int totalRows, int totalColumns)
                    // freezes rows above and columns to the left of the specified cell.
                    ws.FreezePanes("C3", 3, 3);

                    // Force a full garbage collection after each operation to get a clearer picture
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();

                    long currentMemory = GC.GetTotalMemory(true);
                    memoryAfterFreeze.Add(currentMemory);
                    Console.WriteLine($"After freezing sheet {i + 1}/{sheetCount}: {currentMemory:N0} bytes (Δ {currentMemory - baseline:N0})");
                }

                // Analyze the memory deltas
                Console.WriteLine();
                Console.WriteLine("Memory usage delta per sheet (bytes):");
                for (int i = 0; i < sheetCount; i++)
                {
                    long delta = memoryAfterFreeze[i] - baseline;
                    Console.WriteLine($"Sheet {i + 1}: {delta:N0}");
                }

                // Optional: Save the workbook to a temporary file to verify it is still functional
                string tempPath = Path.Combine(Path.GetTempPath(), $"FreezePanesTest_{Guid.NewGuid()}.xlsx");
                try
                {
                    workbook.Save(tempPath, SaveFormat.Xlsx);
                    Console.WriteLine();
                    Console.WriteLine($"Workbook saved successfully to: {tempPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }

                // Clean up the temporary file
                try
                {
                    if (File.Exists(tempPath))
                    {
                        File.Delete(tempPath);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error deleting temporary file: {ex.Message}");
                }
            }

            // Final GC to release all managed resources before program exit
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            Console.WriteLine();
            Console.WriteLine("Memory profiling completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}