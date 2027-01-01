using System;
using System.IO;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Replaces the background picture of a comment with a new image loaded from a file path.
    /// Usage:
    ///   Program.exe <workbookPath> <cellAddress> <newImagePath> <outputPath>
    /// Example:
    ///   Program.exe input.xlsx A1 newBackground.png output.xlsx
    /// </summary>
    static void Main(string[] args)
    {
        if (args.Length != 4)
        {
            Console.WriteLine("Incorrect number of arguments.");
            Console.WriteLine("Usage: Program.exe <workbookPath> <cellAddress> <newImagePath> <outputPath>");
            return;
        }

        string workbookPath = args[0];
        string cellAddress = args[1];
        string newImagePath = args[2];
        string outputPath = args[3];

        // Validate input files
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Workbook file not found: {workbookPath}");
            return;
        }

        if (!File.Exists(newImagePath))
        {
            Console.WriteLine($"Image file not found: {newImagePath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);
            Worksheet worksheet = workbook.Worksheets[0]; // For simplicity, work with the first sheet

            // Ensure the target cell exists
            Cell targetCell = worksheet.Cells[cellAddress];
            if (targetCell == null)
            {
                Console.WriteLine($"Cell address '{cellAddress}' is invalid.");
                return;
            }

            // Add a comment to the cell if it does not already exist
            int commentIndex = worksheet.Comments.Add(cellAddress);
            Comment comment = worksheet.Comments[commentIndex];

            // Optional: set some default note text if the comment is newly created
            if (string.IsNullOrEmpty(comment.Note))
                comment.Note = "Sample comment";

            // Load the new image data
            byte[] imageData = File.ReadAllBytes(newImagePath);

            // -----------------------------------------------------------------
            // Aspose.Cells provides two ways to set a background picture for a comment:
            // 1. Comment.SetBackgroundPicture(string imagePath)   (available in newer versions)
            // 2. Comment.BackgroundPicture (returns a Picture object) where you can assign the image bytes.
            // The code below tries the first method; if it does not exist, it falls back to the second.
            // -----------------------------------------------------------------

            bool backgroundSet = false;

            // Attempt 1: use SetBackgroundPicture(string) if the method exists
            var setBgMethod = typeof(Comment).GetMethod("SetBackgroundPicture", new[] { typeof(string) });
            if (setBgMethod != null)
            {
                // Directly pass the file path
                setBgMethod.Invoke(comment, new object[] { newImagePath });
                backgroundSet = true;
                Console.WriteLine("Background picture set using Comment.SetBackgroundPicture(string).");
            }
            else
            {
                // Attempt 2: use the BackgroundPicture property (returns a Picture)
                var bgProp = typeof(Comment).GetProperty("BackgroundPicture");
                if (bgProp != null && bgProp.CanRead && bgProp.CanWrite)
                {
                    // The property returns a Picture object; we need to assign the image bytes to it.
                    // Picture class has a property "Image" (byte[]) or a method "SetImage(byte[])".
                    object pictureObj = bgProp.GetValue(comment);
                    if (pictureObj != null)
                    {
                        var pictureType = pictureObj.GetType();

                        // Try to set via Image property
                        var imgProp = pictureType.GetProperty("Image");
                        if (imgProp != null && imgProp.CanWrite)
                        {
                            imgProp.SetValue(pictureObj, imageData);
                            backgroundSet = true;
                            Console.WriteLine("Background picture set via Comment.BackgroundPicture.Image property.");
                        }
                        else
                        {
                            // Try SetImage(byte[])
                            var setImgMethod = pictureType.GetMethod("SetImage", new[] { typeof(byte[]) });
                            if (setImgMethod != null)
                            {
                                setImgMethod.Invoke(pictureObj, new object[] { imageData });
                                backgroundSet = true;
                                Console.WriteLine("Background picture set via Picture.SetImage(byte[]) method.");
                            }
                        }
                    }
                }
            }

            if (!backgroundSet)
            {
                Console.WriteLine("Failed to set the background picture of the comment. The required API may not be available in this version of Aspose.Cells.");
                return;
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}