using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (you can also load an existing file)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Optional: add some sample data so the PDF is not empty
            worksheet.Cells["A1"].PutValue("Aspose.Cells PDF Export Demo");
            worksheet.Cells["A2"].PutValue(DateTime.Now.ToString());

            // Set the page setup zoom to 80%
            // This controls the scaling factor when printing/saving to PDF
            worksheet.PageSetup.Zoom = 80;

            // Export the workbook (the worksheet) to PDF
            string outputPath = "WorksheetZoom80.pdf";
            workbook.Save(outputPath, SaveFormat.Pdf);

            Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}