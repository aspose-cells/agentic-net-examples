using System;
using System.Collections.Concurrent;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsThreadSafetyDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook in memory
                Workbook workbook = new Workbook();

                // Enable multi‑threaded reading (thread‑safe read operations)
                // Note: EnableThreadSafety property may not be available in older versions.
                // If supported, uncomment the following line:
                // workbook.Settings.EnableThreadSafety = true;

                // Access the first worksheet and set a known value in cell A1
                Worksheet worksheet = workbook.Worksheets[0];
                const string expectedValue = "ThreadSafeTest";
                worksheet.Cells["A1"].PutValue(expectedValue);

                // Number of concurrent readers
                const int readerCount = 20;

                // Collection to hold values read by each thread
                ConcurrentBag<string> readValues = new ConcurrentBag<string>();

                // Create and start tasks that read the same cell simultaneously
                Task[] tasks = new Task[readerCount];
                for (int i = 0; i < readerCount; i++)
                {
                    tasks[i] = Task.Run(() =>
                    {
                        try
                        {
                            // Read the cell value
                            string value = worksheet.Cells["A1"].StringValue;
                            readValues.Add(value);
                        }
                        catch (Exception ex)
                        {
                            // Capture any exception as a distinct marker
                            readValues.Add($"EXCEPTION: {ex.Message}");
                        }
                    });
                }

                // Wait for all reading tasks to complete
                Task.WaitAll(tasks);

                // Verify that every read returned the expected value
                bool allMatch = true;
                foreach (var val in readValues)
                {
                    if (val != expectedValue)
                    {
                        allMatch = false;
                        Console.WriteLine($"MISMATCH detected: \"{val}\"");
                    }
                }

                if (allMatch)
                {
                    Console.WriteLine($"All {readerCount} threads successfully read the cell value \"{expectedValue}\".");
                }
                else
                {
                    Console.WriteLine("Thread safety test failed: one or more threads did not read the expected value.");
                }

                // Optional: Save the workbook to verify that the file is still valid
                try
                {
                    string outputPath = "ThreadSafetyDemo.xlsx";

                    // Ensure the directory exists (prevent potential FileNotFoundException)
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath)) ?? string.Empty;
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\" for manual inspection.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}