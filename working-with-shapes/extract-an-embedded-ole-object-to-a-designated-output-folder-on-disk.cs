using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input workbook path and output folder path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> <outputFolder>");
            return;
        }

        string inputPath = args[0];
        string outputFolder = args[1];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Ensure the output directory exists
            Directory.CreateDirectory(outputFolder);

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                OleObjectCollection oleObjects = sheet.OleObjects;

                for (int i = 0; i < oleObjects.Count; i++)
                {
                    OleObject ole = oleObjects[i];

                    try
                    {
                        // Retrieve the embedded OLE data
                        byte[] data = ole.ObjectData;
                        if (data == null || data.Length == 0)
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" OLE object #{i} contains no data. Skipping.");
                            continue;
                        }

                        // Determine a file extension based on the OLE object's format
                        string extension = GetExtensionFromFileFormat(ole.FileFormatType);

                        // Use the OLE object's label if available; otherwise generate a name
                        string label = ole.Label;
                        string safeLabel = string.IsNullOrWhiteSpace(label) ? $"OleObject_{i}" : MakeFileNameSafe(label);

                        // Build a unique file name
                        string baseName = Path.GetFileNameWithoutExtension(inputPath);
                        string fileName = $"{baseName}_{sheet.Name}_{safeLabel}{extension}";
                        string outputPath = Path.Combine(outputFolder, fileName);

                        // Write the data to disk
                        File.WriteAllBytes(outputPath, data);
                        Console.WriteLine($"Extracted OLE object to \"{outputPath}\".");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to extract OLE object #{i} from worksheet \"{sheet.Name}\": {ex.Message}");
                    }
                }
            }

            Console.WriteLine("OLE extraction completed successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    // Maps Aspose.Cells FileFormatType to a common file extension
    private static string GetExtensionFromFileFormat(FileFormatType format)
    {
        // Only include formats that are defined in the current Aspose.Cells version
        switch (format)
        {
            case FileFormatType.Xlsx: return ".xlsx";
            case FileFormatType.Pptx: return ".pptx";
            case FileFormatType.Ppt:  return ".ppt";
            case FileFormatType.Docx: return ".docx";
            case FileFormatType.Doc:  return ".doc";
            case FileFormatType.Pdf:  return ".pdf";
            case FileFormatType.Png:  return ".png";
            default: return ".bin";
        }
    }

    // Sanitizes a string for use as a Windows file name
    private static string MakeFileNameSafe(string name)
    {
        foreach (char invalid in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(invalid, '_');
        }
        return name;
    }
}