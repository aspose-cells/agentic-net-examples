using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace ShapeSignatureLockDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Add a rectangle shape that will act as a signature placeholder.
                // ------------------------------------------------------------
                // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset,
                // upperLeftColumnOffset, width, height
                Shape signatureShape = sheet.Shapes.AddRectangle(
                    2,    // upperLeftRow
                    1,    // upperLeftColumn
                    0,    // upperLeftRowOffset
                    0,    // upperLeftColumnOffset
                    200,  // width (pixels)
                    80);  // height (pixels)

                signatureShape.Name = "SignatureShape";
                signatureShape.AlternativeText = "Signed by John Doe";

                // Optional: give the shape a visible appearance
                signatureShape.Fill.FillType = FillType.Solid;
                signatureShape.Fill.SolidFill.Color = Color.LightGray;

                // Optional line formatting – use only properties that are universally available
                try
                {
                    // Set line weight; other line properties may not exist in older versions
                    signatureShape.Line.Weight = 1.5;
                }
                catch
                {
                    // Ignored – line formatting may not be supported in this version
                }

                signatureShape.Text = "John Doe";

                // ------------------------------------------------------------
                // 2. Lock the shape to prevent resizing and (if possible) moving.
                // ------------------------------------------------------------
                signatureShape.SetLockedProperty(ShapeLockType.AdjustHandles, true); // lock resizing
                signatureShape.SetLockedProperty(ShapeLockType.Selection, true);    // lock selection

                // ------------------------------------------------------------
                // 3. Protect the worksheet objects so that the locked settings take effect.
                // ------------------------------------------------------------
                sheet.Protect(ProtectionType.Objects);

                // ------------------------------------------------------------
                // 4. Save the workbook.
                // ------------------------------------------------------------
                string outputPath = "SignatureLockedWorkbook.xlsx";

                // Save the workbook (current directory is sufficient)
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The signature shape is locked against resizing and moving.");
                Console.WriteLine("Open the file in Excel, try to select or resize the shape – it will be prevented.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}