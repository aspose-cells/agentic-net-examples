// Title: Load an Excel workbook from a byte array using MemoryStream and the Aspose.Cells Workbook(Stream) constructor in C#
// Common Searches: c# aspocells load workbook from byte[] without saving to file | how to open xlsx from memory stream using aspocells workbook constructor | read excel data stored in a byte array with aspocells in .net | using aspocells Workbook(Stream) to import in‑memory xlsx file in c# | convert byte array to aspocells workbook object
// Tags: Aspose.Cells load workbook from MemoryStream | Workbook(Stream) constructor C# | open XLSX from byte array Aspose.Cells | in‑memory Excel file processing Aspose.Cells | read Excel bytes without disk Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a sample workbook, saves it to a byte array in XLSX format, wraps the array in a MemoryStream, and then opens the workbook with Aspose.Cells' Workbook(Stream) constructor, confirming successful loading by printing the worksheet count and the value of cell A1.
class Program
{
    static void Main()
    {
        try
        {
            // Step 1: Create a sample workbook and obtain its binary representation.
            byte[] workbookBytes = CreateSampleWorkbookBytes();

            // Step 2: Wrap the byte array in a MemoryStream.
            using (MemoryStream stream = new MemoryStream(workbookBytes))
            {
                // Step 3: Open the workbook from the stream using the Workbook(Stream) constructor.
                Workbook workbook = new Workbook(stream);

                // Demonstrate that the workbook was loaded successfully.
                Console.WriteLine($"Workbook loaded. Worksheet count: {workbook.Worksheets.Count}");

                // Access a cell to show that data is intact.
                Cell firstCell = workbook.Worksheets[0].Cells["A1"];
                Console.WriteLine($"Cell A1 value: {firstCell.StringValue}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.GetType().Name} - {ex.Message}");
        }
    }

    /// <returns>Byte array containing the XLSX file.</returns>
    private static byte[] CreateSampleWorkbookBytes()
    {
        using (MemoryStream ms = new MemoryStream())
        {
            // Create a new workbook.
            Workbook tempWorkbook = new Workbook();

            // Populate some data.
            Worksheet sheet = tempWorkbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Hello from byte array!");
            sheet.Cells["B2"].PutValue(DateTime.Now);

            // Save the workbook to the memory stream in XLSX format.
            tempWorkbook.Save(ms, SaveFormat.Xlsx);

            // Return the raw bytes.
            return ms.ToArray();
        }
    }
}
