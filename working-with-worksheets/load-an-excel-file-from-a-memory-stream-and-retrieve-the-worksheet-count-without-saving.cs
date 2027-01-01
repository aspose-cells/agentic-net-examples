using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMemoryStreamDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Step 1: Create a sample workbook in memory with two worksheets.
                using (Workbook sourceWorkbook = new Workbook())
                {
                    // Rename the default worksheet.
                    sourceWorkbook.Worksheets[0].Name = "FirstSheet";

                    // Add a second worksheet.
                    int secondIndex = sourceWorkbook.Worksheets.Add();
                    sourceWorkbook.Worksheets[secondIndex].Name = "SecondSheet";

                    // Populate a few cells (optional, just to have content).
                    sourceWorkbook.Worksheets[0].Cells["A1"].PutValue("Hello");
                    sourceWorkbook.Worksheets[1].Cells["B2"].PutValue(123);

                    // Step 2: Save the workbook to a MemoryStream.
                    using (MemoryStream memoryStream = new MemoryStream())
                    {
                        sourceWorkbook.Save(memoryStream, SaveFormat.Xlsx);

                        // Important: reset the stream position before reading.
                        memoryStream.Position = 0;

                        // Step 3: Load a new workbook from the same MemoryStream.
                        using (Workbook loadedWorkbook = new Workbook(memoryStream))
                        {
                            // Step 4: Retrieve and display the worksheet count.
                            int worksheetCount = loadedWorkbook.Worksheets.Count;
                            Console.WriteLine($"Worksheet count loaded from memory stream: {worksheetCount}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // Any exception is written to the console; no failures are hidden.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}