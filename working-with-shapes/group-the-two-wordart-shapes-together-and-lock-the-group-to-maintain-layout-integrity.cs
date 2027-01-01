// Title: Group two WordArt shapes and lock the group in an Excel workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to group WordArt shapes on a worksheet | Lock a grouped WordArt object in Excel using Aspose.Cells protection | Protect worksheet objects to prevent moving shape groups in Aspose.Cells | Create a named WordArt group in an Excel file with Aspose.Cells .NET | Save grouped WordArt as Xlsx using Aspose.Cells API
// Tags: group WordArt shapes Aspose.Cells | worksheet objects protection Aspose.Cells | lock shape group Excel .NET | named WordArt group Aspose.Cells | save grouped shapes as Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupWordArtDemo
{
    // The example creates two WordArt shapes, adds them to a worksheet, groups them into a single shape, assigns a name to the group, protects the worksheet for objects to lock the group, and saves the workbook as GroupedWordArt.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add two WordArt shapes
                // -----------------------------------------------------------------
                // Parameters: style, text, topRow, top (pixel), leftColumn, left (pixel), height, width
                Shape wordArt1 = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "First WordArt",
                    2,   // top row
                    10,  // top offset in pixels
                    2,   // left column
                    10,  // left offset in pixels
                    100, // height in pixels
                    300  // width in pixels
                );

                Shape wordArt2 = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle2,
                    "Second WordArt",
                    6,   // top row (placed lower than the first)
                    10,
                    6,
                    10,
                    100,
                    300
                );

                // Optional: give them recognizable names
                wordArt1.Name = "WordArtOne";
                wordArt2.Name = "WordArtTwo";

                // -----------------------------------------------------------------
                // 3. Group the two WordArt shapes
                // -----------------------------------------------------------------
                // The Group method accepts an array of Shape objects and returns the
                // newly created group shape.
                Shape[] shapesToGroup = new Shape[] { wordArt1, wordArt2 };
                Shape groupShape = sheet.Shapes.Group(shapesToGroup);

                // Give the group a name for later reference
                groupShape.Name = "WordArtGroup";

                // -----------------------------------------------------------------
                // 4. Lock the group to keep its layout intact
                // -----------------------------------------------------------------
                // Aspose.Cells does not expose a direct "Locked" property on Shape,
                // but protecting the worksheet for objects will prevent any shape
                // (including groups) from being moved, resized or deleted.
                sheet.Protect(ProtectionType.Objects);

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "GroupedWordArt.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
                Console.WriteLine("The two WordArt shapes are grouped and the group is locked by worksheet protection.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
