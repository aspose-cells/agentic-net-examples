using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path to the image that will be inserted as a picture.
        // Ensure that this file exists in the same folder as the executable or provide a full path.
        const string imagePath = "sample.jpg";

        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Image file '{imagePath}' not found. Please place a valid image file in the working directory.");
            return;
        }

        // 1. Create a new workbook and get the first worksheet.
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // 2. Populate some data that will be linked to the picture.
        //    In this example we use cell A1 to store a simple text value.
        Cells cells = worksheet.Cells;
        cells["A1"].PutValue("Initial linked value");

        // 3. Add a picture shape to the worksheet.
        //    The picture is placed starting at row 2, column 2 (zero‑based indexes).
        ShapeCollection shapes = worksheet.Shapes;
        Picture picture;
        using (FileStream imageStream = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
        {
            // AddPicture(topRow, leftColumn, bottomRow, rightColumn, stream)
            picture = shapes.AddPicture(2, 2, 6, 6, imageStream);
        }

        // 4. Link the picture to cell A1.
        //    The picture will move/size together with the linked cell.
        //    The two boolean parameters indicate whether the row and column parts of the address are absolute.
        picture.SetLinkedCell("$A$1", true, true);

        // 5. Change the linked cell value.
        cells["A1"].PutValue("Updated linked value");

        // 6. Refresh the picture so that it reflects any changes caused by the linked cell.
        //    For picture shapes the UpdateSelectedValue method does not affect the image itself,
        //    but calling it ensures that any internal state related to linked cells is refreshed.
        picture.UpdateSelectedValue();

        // 7. Re‑calculate formulas (if any) to keep the workbook consistent.
        workbook.CalculateFormula();

        // 8. Save the workbook.
        const string outputPath = "UpdatedPictureDemo.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved to '{outputPath}'. The picture is linked to cell A1 and reflects the updated value.");
    }
}