// Title: How to save an Aspose.Cells workbook to a MemoryStream and then write it as an XLSX file using C#
// Common Searches: C# Aspose.Cells save workbook to MemoryStream then to disk | write workbook from MemoryStream to file with Aspose.Cells SaveFormat.Xlsx | using Aspose.Cells Save method overload with Stream in .NET | export Aspose.Cells workbook to file without intermediate file using MemoryStream | Aspose.Cells example for copying a MemoryStream to a FileStream
// Tags: Aspose.Cells workbook Save to MemoryStream | SaveFormat.Xlsx stream overload Aspose.Cells | Copy MemoryStream to FileStream C# | Write workbook from stream to disk Aspose.Cells | C# Aspose.Cells export workbook to XLSX file

using System;
using System.IO;
using Aspose.Cells;

// Demonstrates creating an Aspose.Cells Workbook, saving it to a MemoryStream in XLSX format, resetting the stream position, and then copying the stream to a FileStream to write the workbook file to disk, with console output of the file path and size.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and add some data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";
            sheet.Cells["A1"].PutValue("Hello");
            sheet.Cells["B1"].PutValue("Aspose.Cells");
            sheet.Cells["A2"].PutValue(DateTime.Now);

            // Save the workbook to a memory stream
            using (MemoryStream memoryStream = new MemoryStream())
            {
                // The Save method overload takes a Stream and a SaveFormat enum
                workbook.Save(memoryStream, SaveFormat.Xlsx);

                // Reset the stream position to the beginning before reading
                memoryStream.Position = 0;

                // Define the output file path
                string outputFilePath = Path.Combine(
                    Environment.CurrentDirectory,
                    "WorkbookFromMemory.xlsx");

                // Write the memory stream contents to disk
                using (FileStream fileStream = new FileStream(
                    outputFilePath,
                    FileMode.Create,
                    FileAccess.Write))
                {
                    memoryStream.CopyTo(fileStream);
                }

                Console.WriteLine($"Workbook successfully written to: {outputFilePath}");
                Console.WriteLine($"File size: {new FileInfo(outputFilePath).Length} bytes");
            }

            // Clean up the workbook instance
            workbook.Dispose();
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
