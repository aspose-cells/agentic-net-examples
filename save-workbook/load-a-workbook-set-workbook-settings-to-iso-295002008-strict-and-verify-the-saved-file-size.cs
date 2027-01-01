using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsComplianceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define paths for the output workbook
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ComplianceStrictDemo.xlsx");

            try
            {
                // 1. Create a new workbook (or load an existing one)
                Workbook workbook = new Workbook();

                // Add some sample data to ensure the file is not empty
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";
                sheet.Cells["A1"].PutValue("Compliance Demo");
                sheet.Cells["B2"].PutValue(DateTime.Now);
                sheet.Cells["C3"].PutValue(12345.6789);

                // 2. Set the workbook compliance to ISO 29500‑2008 strict
                // This uses the OoxmlCompliance enum defined in Aspose.Cells
                workbook.Settings.Compliance = OoxmlCompliance.Iso29500_2008_Strict;

                // 3. Save the workbook to the specified path
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // 4. Verify the saved file size
                FileInfo fileInfo = new FileInfo(outputPath);
                long fileSizeBytes = fileInfo.Length;

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine($"File size: {fileSizeBytes} bytes");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}