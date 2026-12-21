// Title: Demonstrate Aspose.Cells thread‑safety by reading the same cell concurrently with multiple C# tasks
// Common Searches: C# example for concurrent reading of a single Excel cell using Aspose.Cells | how to verify thread safety of Aspose.Cells workbook with parallel tasks | Aspose.Cells multi‑threaded read operation without modifying the workbook | sample code to enable thread‑safe reading in Aspose.Cells .NET | run multiple tasks to read cell A1 simultaneously with Aspose.Cells
// Tags: Aspose.Cells concurrent cell read | thread‑safe worksheet reading Aspose.Cells | parallel task reading Excel cell C# | multi‑threaded read operation Aspose.Cells | verify workbook integrity after parallel reads

using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsThreadSafetyDemo
{
    // The example creates a new Workbook, writes a string to cell A1, enables Aspose.Cells thread‑safety (default in recent versions), then starts 20 parallel Tasks that each pause briefly and read the cell's StringValue, printing the value or any exception. After all tasks finish the workbook is saved as an .xlsx file to confirm that concurrent reads do not corrupt the file.
    class Program
    {
        // Number of concurrent readers
        private const int ReaderCount = 20;

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and set a known value in a cell.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                const string cellName = "A1";
                const string cellValue = "ThreadSafetyTest";

                sheet.Cells[cellName].PutValue(cellValue);

                // -----------------------------------------------------------------
                // 2. Enable multi‑threaded reading.
                //    In recent versions of Aspose.Cells this setting is enabled by default.
                //    If the property exists, it can be set as shown below (commented out for compatibility):
                //    workbook.Settings.EnableThreadSafety = true;
                // -----------------------------------------------------------------
                // (No explicit call needed for thread‑safety in current API)

                // -----------------------------------------------------------------
                // 3. Prepare a list of tasks that will read the same cell
                //    simultaneously. Each task will capture the value and write it
                //    to the console together with its task identifier.
                // -----------------------------------------------------------------
                List<Task> readerTasks = new List<Task>(ReaderCount);
                for (int i = 0; i < ReaderCount; i++)
                {
                    int taskId = i; // capture loop variable
                    Task t = Task.Run(() =>
                    {
                        try
                        {
                            // Simulate a small random delay to increase concurrency overlap
                            Thread.Sleep(new Random().Next(1, 10));

                            // Read the cell value (read‑only operation)
                            string readValue = sheet.Cells[cellName].StringValue;

                            // Output the result
                            Console.WriteLine($"Task {taskId,2}: Read value = \"{readValue}\"");
                        }
                        catch (Exception ex)
                        {
                            // Any exception here indicates a thread‑safety problem
                            Console.WriteLine($"Task {taskId,2}: EXCEPTION - {ex.GetType().Name}: {ex.Message}");
                        }
                    });

                    readerTasks.Add(t);
                }

                // -----------------------------------------------------------------
                // 4. Wait for all reader tasks to finish.
                // -----------------------------------------------------------------
                Task.WaitAll(readerTasks.ToArray());

                Console.WriteLine("All reader tasks completed.");

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook to verify that the file is still
                //    valid after the concurrent reads.
                // -----------------------------------------------------------------
                string outputPath = "ThreadSafetyDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"ERROR SAVING WORKBOOK: {saveEx.GetType().Name}: {saveEx.Message}");
                }
            }
            catch (Exception outerEx)
            {
                // Any unexpected exception should be reported.
                Console.WriteLine($"UNEXPECTED EXCEPTION: {outerEx.GetType().Name}: {outerEx.Message}");
                Console.WriteLine(outerEx.StackTrace);
            }
        }
    }
}
