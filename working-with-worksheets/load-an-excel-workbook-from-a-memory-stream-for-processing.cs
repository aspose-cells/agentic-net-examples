using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a sample workbook in memory
        byte[] excelData = CreateSampleWorkbook();

        // Load the workbook from the memory stream
        using (MemoryStream memoryStream = new MemoryStream(excelData))
        {
            // Define load options (optional but explicit)
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

            // Initialize the Workbook with the stream and load options
            Workbook workbook = new Workbook(memoryStream, loadOptions);

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Read a value from cell A1 and display it
            object originalValue = worksheet.Cells["A1"].Value;
            Console.WriteLine($"Original value in A1: {originalValue}");

            // Modify a cell value
            worksheet.Cells["B2"].PutValue("Processed");
            Console.WriteLine("Cell B2 updated with 'Processed'.");

            // Save the modified workbook to a file
            string outputPath = "ProcessedWorkbook.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to: {outputPath}");
        }
    }

    // Helper method to create a simple workbook and return its bytes
    static byte[] CreateSampleWorkbook()
    {
        using (MemoryStream ms = new MemoryStream())
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Cells["A1"].PutValue("Original");
            ws.Cells["B1"].PutValue(123);
            wb.Save(ms, SaveFormat.Xlsx);
            return ms.ToArray();
        }
    }
}