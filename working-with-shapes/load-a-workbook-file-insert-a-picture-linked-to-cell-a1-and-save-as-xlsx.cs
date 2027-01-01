// Title: Insert a picture into cell A1 of an existing XLSX workbook using Aspose.Cells for .NET and save the file
// Common Searches: Aspose.Cells C# add picture to cell A1 from file stream | Insert image anchored to a specific cell in an existing workbook with Aspose.Cells | Save workbook as XLSX after adding a picture shape in .NET | C# Aspose.Cells set alternative text for inserted picture | Load workbook, add picture to A1, and export to XLSX using Aspose.Cells
// Tags: add picture to worksheet cell Aspose.Cells | anchor image to cell A1 C# | save workbook as xlsx after inserting shape | picture shape from file stream Aspose.Cells | set alternative text for picture Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an existing XLSX workbook, checks that both the workbook and a PNG image exist, inserts the image as a picture shape anchored to cell A1 using the AddPicture overload with a file stream, optionally assigns alternative text, and then saves the modified workbook as a new XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed or pass via command‑line arguments
        string workbookPath = "input.xlsx";
        string picturePath = "picture.png";
        string outputPath = "output.xlsx";

        // Verify that the source files exist
        if (!File.Exists(workbookPath))
        {
            Console.Error.WriteLine($"Error: Workbook file not found at \"{workbookPath}\".");
            return;
        }

        if (!File.Exists(picturePath))
        {
            Console.Error.WriteLine($"Error: Picture file not found at \"{picturePath}\".");
            return;
        }

        try
        {
            // Load the existing workbook
            Workbook workbook = new Workbook(workbookPath);

            // Work with the first worksheet (index 0)
            Worksheet worksheet = workbook.Worksheets[0];

            // Obtain the shape collection for the worksheet
            ShapeCollection shapes = worksheet.Shapes;

            // Add the picture anchored to cell A1 (row 0, column 0)
            // Using the overload: AddPicture(int topRow, int leftColumn, int bottomRow, int rightColumn, Stream stream)
            using (FileStream pictureStream = new FileStream(picturePath, FileMode.Open, FileAccess.Read))
            {
                Picture picture = shapes.AddPicture(
                    topRow: 0,          // Upper‑left row (A1)
                    leftColumn: 0,      // Upper‑left column (A1)
                    bottomRow: 0,       // Lower‑right row (same cell to anchor)
                    rightColumn: 0,     // Lower‑right column (same cell to anchor)
                    stream: pictureStream);

                // Optional: set a descriptive alternative text
                picture.AlternativeText = "Picture linked to cell A1";
            }

            // Save the modified workbook as XLSX
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
