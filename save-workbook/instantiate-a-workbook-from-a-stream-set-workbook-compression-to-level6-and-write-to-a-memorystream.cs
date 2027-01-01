// Title: Load an Excel workbook from a MemoryStream, apply XLSB Level 6 compression with XlsbSaveOptions, and save to another MemoryStream using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load workbook from MemoryStream and save as XLSB with Level 6 compression | how to configure XlsbSaveOptions for Level6 compression in Aspose.Cells .NET | save Excel workbook to MemoryStream with XLSB compression using Aspose.Cells | C# example setting OoxmlCompressionType.Level6 in Aspose.Cells | convert in‑memory workbook to compressed XLSB stream Aspose.Cells
// Tags: XlsbSaveOptions compression Level6 Aspose.Cells | load workbook from stream C# Aspose.Cells | save workbook to stream with XLSB compression | OoxmlCompressionType Level6 usage | in‑memory Excel to XLSB Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a simple workbook, writes it to a source MemoryStream as XLSX, reloads it from that stream, configures XlsbSaveOptions with OoxmlCompressionType.Level6, and then saves the workbook into a new MemoryStream as a compressed XLSB file, outputting the resulting stream size.
class Program
{
    static void Main()
    {
        // Step 1: Create a simple workbook and save it to a MemoryStream (source stream)
        MemoryStream sourceStream = new MemoryStream();
        try
        {
            Workbook tempWorkbook = new Workbook();
            Worksheet sheet = tempWorkbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("Hello");
            sheet.Cells["B1"].PutValue("World");
            // Save as XLSX into the source stream
            tempWorkbook.Save(sourceStream, SaveFormat.Xlsx);
            // Reset position to the beginning for reading
            sourceStream.Position = 0;
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error creating source workbook: " + ex.Message);
            return;
        }

        // Step 2: Load a workbook from the source stream
        Workbook workbook;
        try
        {
            workbook = new Workbook(sourceStream);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error loading workbook from stream: " + ex.Message);
            return;
        }

        // Step 3: Set compression to Level6 using XlsbSaveOptions
        XlsbSaveOptions saveOptions = new XlsbSaveOptions
        {
            CompressionType = OoxmlCompressionType.Level6
        };

        // Step 4: Save the workbook to a new MemoryStream with the specified compression
        using (MemoryStream targetStream = new MemoryStream())
        {
            try
            {
                workbook.Save(targetStream, saveOptions);
                Console.WriteLine("Workbook saved to MemoryStream with Level6 compression.");
                Console.WriteLine("Resulting stream length: " + targetStream.Length + " bytes");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook to stream: " + ex.Message);
            }
        }

        // Clean up
        sourceStream.Dispose();
        workbook.Dispose();
    }
}
