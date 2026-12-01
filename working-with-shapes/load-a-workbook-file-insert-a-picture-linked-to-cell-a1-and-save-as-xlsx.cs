// Title: Insert a picture anchored to cell A1 in an existing workbook and save it as XLSX using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells insert picture into specific cell and export workbook to XLSX | How to anchor an image to cell A1 using Aspose.Cells ShapeCollection AddPicture | Load existing Excel file and add picture linked to a cell with Aspose.Cells for .NET | Aspose.Cells AddPicture overload to place image in cell A1 and save as xlsx | Insert image into first worksheet cell programmatically with Aspose.Cells C#
// Tags: Aspose.Cells AddPicture anchored to cell | insert image into worksheet cell C# | save workbook as XLSX Aspose.Cells | load existing workbook Aspose.Cells | ShapeCollection picture insertion C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPictureInsert
{
    // The example validates file paths, loads an existing workbook, accesses the first worksheet's ShapeCollection, inserts an image stream into cell A1 by using the AddPicture overload with identical top‑left and bottom‑right cell indices, and then saves the modified workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // args[0] - path to the source workbook (must exist)
            // args[1] - path to the image file to insert (must exist)
            // args[2] - path where the resulting workbook will be saved (will be overwritten if exists)

            if (args.Length != 3)
            {
                Console.WriteLine("Usage: AsposeCellsPictureInsert <workbookPath> <imagePath> <outputPath>");
                return;
            }

            string workbookPath = args[0];
            string imagePath = args[1];
            string outputPath = args[2];

            // Validate input workbook
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Validate image file
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(workbookPath);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first worksheet

                // Get the shape collection of the worksheet
                ShapeCollection shapes = worksheet.Shapes;

                // Insert the picture anchored to cell A1 (row 0, column 0)
                // Using the overload that specifies top-left and bottom-right cell indices.
                // By setting both top/bottom rows and left/right columns to the same cell,
                // the picture will be linked to that single cell.
                using (FileStream imageStream = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
                {
                    // topRow, leftColumn, bottomRow, rightColumn, stream
                    shapes.AddPicture(0, 0, 0, 0, imageStream);
                }

                // Save the workbook as XLSX
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
