using System;
using Aspose.Cells;

namespace AsposeCellsHeaderExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // If you have an Aspose.Cells license, uncomment and set the path to your license file.
                // var license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Create a new workbook (default format is XLSX).
                using (Workbook workbook = new Workbook())
                {
                    // Access the first worksheet.
                    Worksheet worksheet = workbook.Worksheets[0];

                    // Set a centered header text using SetHeader (section 1 = center).
                    worksheet.PageSetup.SetHeader(1, "Centered Header Text");

                    // Define the output file path.
                    string outputPath = "CenteredHeaderWorkbook.xlsx";

                    // Save the workbook as XLSX.
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating or saving the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}