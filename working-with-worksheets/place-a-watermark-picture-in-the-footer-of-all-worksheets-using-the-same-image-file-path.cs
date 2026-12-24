using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the image that will be used as a watermark in the footer.
        // Change this path to point to a valid image file on your system.
        string imagePath = "watermark.png";

        // Verify that the image file exists.
        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
            return;
        }

        // Load the image bytes.
        byte[] imageBytes;
        try
        {
            imageBytes = File.ReadAllBytes(imagePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reading image file: {ex.Message}");
            return;
        }

        // Create a new workbook (you can also load an existing workbook if needed).
        Workbook workbook = new Workbook();

        // Add some sample data to demonstrate that the workbook works.
        Worksheet ws0 = workbook.Worksheets[0];
        ws0.Name = "Sheet1";
        ws0.Cells["A1"].PutValue("Sample data on Sheet1");
        ws0.Cells["A2"].PutValue(DateTime.Now);

        // Add a second worksheet to prove that the watermark is applied to all sheets.
        int sheetIndex = workbook.Worksheets.Add();
        Worksheet ws1 = workbook.Worksheets[sheetIndex];
        ws1.Name = "Sheet2";
        ws1.Cells["A1"].PutValue("Sample data on Sheet2");

        // Apply the watermark picture to the footer of every worksheet.
        // The footer has three sections: 0 = left, 1 = center, 2 = right.
        // We'll place the picture in the center section (1).
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            PageSetup pageSetup = sheet.PageSetup;

            // Set the picture for the center footer section.
            // The method signature is: SetFooterPicture(int section, byte[] pictureData)
            pageSetup.SetFooterPicture(1, imageBytes);

            // Insert the picture placeholder (&G) into the center footer text.
            // The method signature is: SetFooter(int section, string text)
            pageSetup.SetFooter(1, "&G");
        }

        // Save the workbook.
        string outputPath = "WorkbookWithFooterWatermark.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}