// Title: Add a linked picture from an external URL to an Excel worksheet with Aspose.Cells for .NET without embedding image data
// Common Searches: Aspose.Cells C# add picture from web URL as linked image | How to create an external image reference in an Excel file using Aspose.Cells | Set IsLink property true for picture shape in Aspose.Cells .NET | Prevent image data embedding when inserting picture with Aspose.Cells | AddLinkedPicture method example with external URL in C# | Link image in Excel workbook without storing image bytes Aspose.Cells
// Tags: AddLinkedPicture external URL Aspose.Cells | IsLink property linked picture | prevent image embedding Aspose.Cells | linked picture shape Excel .NET | linked image reference workbook

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LinkedPictureDemo
{
    // The example creates a new Workbook, adds a linked picture to the first worksheet using AddLinkedPicture with an external image URL, sets the picture's IsLink property to true, verifies that the image data is not embedded (Data is null), and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to save the resulting workbook
            const string outputPath = "LinkedPictureDemo.xlsx";

            // URL of the image to be linked (no network access required for linking)
            const string imageUrl = "https://www.example.com/sample.jpg";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Optional: add a label above the picture to indicate it is linked
                worksheet.Cells["A1"].PutValue("Linked picture below (IsLink = true, data not embedded):");

                // Add a linked picture. The method returns a Picture object.
                Picture linkedPicture = worksheet.Shapes.AddLinkedPicture(2, 0, 150, 150, imageUrl);

                // Ensure the picture is marked as a link (explicitly set for clarity)
                linkedPicture.IsLink = true;

                // Verify that the picture data is not embedded (Data should be null for linked pictures)
                bool isDataEmbedded = linkedPicture.Data != null;

                // Output verification results
                Console.WriteLine($"Picture added at cell position (row: 2, column: 0)");
                Console.WriteLine($"IsLink property: {linkedPicture.IsLink}");
                Console.WriteLine($"Is picture data embedded (Data != null): {isDataEmbedded}");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the linked picture:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
