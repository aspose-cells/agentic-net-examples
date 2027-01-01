// Title: Load an Excel workbook from a MemoryStream, change a cell value, and save it back to a MemoryStream with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load workbook from byte array and edit cell | update Excel cell in memory stream using Aspose.Cells .NET | save modified workbook to MemoryStream as XLSX with Aspose.Cells | read and write Excel file from stream without using temporary files Aspose.Cells | how to convert Aspose.Cells workbook to byte array after editing
// Tags: load workbook from memory stream Aspose.Cells | modify cell value Aspose.Cells C# | save workbook to memory stream Aspose.Cells | convert workbook to byte array Aspose.Cells | in‑memory Excel editing Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMemoryStreamDemo
{
    // The example creates a sample XLSX workbook in memory, loads it from a MemoryStream into an Aspose.Cells Workbook, updates cell A1 to "Updated Value", and then saves the modified workbook back into a new MemoryStream, demonstrating in‑memory Excel manipulation without temporary files.
    class Program
    {
        static void Main(string[] args)
        {
            // Step 1: Create a simple workbook in memory (this would normally come from an external source)
            byte[] originalExcelBytes = CreateSampleWorkbook();

            // Step 2: Load the workbook from a MemoryStream
            using (MemoryStream loadStream = new MemoryStream(originalExcelBytes))
            {
                Workbook workbook;
                try
                {
                    workbook = new Workbook(loadStream);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook from stream: {ex.Message}");
                    return;
                }

                // Step 3: Modify a cell value (e.g., set A1 to "Updated Value")
                try
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Cells["A1"].PutValue("Updated Value");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to modify cell: {ex.Message}");
                    return;
                }

                // Step 4: Write the modified workbook back to a new MemoryStream
                using (MemoryStream saveStream = new MemoryStream())
                {
                    try
                    {
                        // Save as XLSX format; you can change SaveFormat if needed
                        workbook.Save(saveStream, SaveFormat.Xlsx);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save workbook to stream: {ex.Message}");
                        return;
                    }

                    // Optional: Verify that the stream now contains data
                    if (saveStream.Length == 0)
                    {
                        Console.WriteLine("Saved stream is empty. Something went wrong.");
                        return;
                    }

                    // Reset position to the beginning if you need to read it later
                    saveStream.Position = 0;

                    // For demonstration, write the stream to a file so you can open it manually
                    const string outputPath = "ModifiedWorkbook.xlsx";
                    try
                    {
                        File.WriteAllBytes(outputPath, saveStream.ToArray());
                        Console.WriteLine($"Modified workbook saved to '{outputPath}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to write output file: {ex.Message}");
                    }
                }
            }
        }

        private static byte[] CreateSampleWorkbook()
        {
            using (MemoryStream ms = new MemoryStream())
            {
                // Create a new workbook (default format is XLSX)
                Workbook wb = new Workbook();

                // Put an initial value into A1
                wb.Worksheets[0].Cells["A1"].PutValue("Original Value");

                // Save the workbook into the memory stream
                wb.Save(ms, SaveFormat.Xlsx);

                // Return the underlying byte array
                return ms.ToArray();
            }
        }
    }
}
