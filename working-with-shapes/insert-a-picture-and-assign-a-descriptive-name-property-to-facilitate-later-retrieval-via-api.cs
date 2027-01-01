using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path to the image that will be inserted.
        // Ensure this file exists in the same folder as the executable or provide a full path.
        string imagePath = "sample.jpg";

        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Image file not found: {Path.GetFullPath(imagePath)}");
            return;
        }

        // -----------------------------------------------------------------
        // 1. Create a new workbook and insert the picture.
        // -----------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Insert picture at cell B2 (row index 1, column index 1)
        int pictureIndex = sheet.Pictures.Add(1, 1, imagePath);
        Picture picture = sheet.Pictures[pictureIndex];

        // Assign a descriptive name to the picture.
        // The Name property is inherited from Shape.
        picture.Name = "CompanyLogo";

        // Optionally set other visual properties.
        picture.BorderLineColor = System.Drawing.Color.DarkGray;
        picture.BorderWeight = 2;

        // Save the workbook containing the picture.
        string outputPath = "WorkbookWithPicture.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved: {Path.GetFullPath(outputPath)}");

        // -----------------------------------------------------------------
        // 2. Demonstrate later retrieval of the picture by its name.
        // -----------------------------------------------------------------
        // Load the workbook we just saved.
        Workbook loadedWorkbook = new Workbook(outputPath);
        Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

        // Retrieve all pictures in the worksheet.
        Picture[] allPictures = loadedSheet.GetAllPictures();

        // Find the picture with the assigned name.
        Picture foundPicture = null;
        foreach (Picture pic in allPictures)
        {
            if (pic.Name == "CompanyLogo")
            {
                foundPicture = pic;
                break;
            }
        }

        if (foundPicture != null)
        {
            Console.WriteLine($"Picture '{foundPicture.Name}' found. " +
                              $"Original size: {foundPicture.OriginalWidth}x{foundPicture.OriginalHeight} pixels.");
        }
        else
        {
            Console.WriteLine("Picture with the name 'CompanyLogo' was not found.");
        }
    }
}