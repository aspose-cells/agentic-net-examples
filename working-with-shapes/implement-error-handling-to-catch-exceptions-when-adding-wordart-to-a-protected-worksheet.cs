using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "ProtectedSheet";

            // Protect the worksheet with a password (all protection types)
            // The overload requires the old password; pass null when not changing it
            worksheet.Protect(ProtectionType.All, "SecretPwd", null);

            // Attempt to add WordArt to the protected worksheet
            try
            {
                // Parameters: style, text, topRow, top, leftColumn, left, height, width
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Protected WordArt",
                    2,      // topRow
                    0,      // top (pixel offset)
                    2,      // leftColumn
                    0,      // left (pixel offset)
                    100,    // height (pixels)
                    300);   // width (pixels)

                Console.WriteLine("WordArt added successfully to the protected worksheet.");
            }
            catch (Exception ex)
            {
                // Expected: an exception because the worksheet is protected
                Console.WriteLine("Failed to add WordArt to a protected worksheet.");
                Console.WriteLine("Exception Message: " + ex.Message);
            }

            // Unprotect the worksheet to allow further modifications
            worksheet.Unprotect("SecretPwd");

            // Now add WordArt again – this time it should succeed
            try
            {
                Shape wordArt = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2,
                    "Unprotected WordArt",
                    5,      // topRow
                    0,      // top
                    5,      // leftColumn
                    0,      // left
                    120,    // height
                    350);   // width

                // Optionally modify WordArt properties
                wordArt.TextEffect.FontBold = true;
                wordArt.TextEffect.FontSize = 16;
                wordArt.TextEffect.FontName = "Arial";

                Console.WriteLine("WordArt added successfully after unprotecting the worksheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error while adding WordArt after unprotecting:");
                Console.WriteLine("Exception Message: " + ex.Message);
            }

            // Save the workbook to verify the result
            string outputPath = "WordArtProtectedDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors in the overall process
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}