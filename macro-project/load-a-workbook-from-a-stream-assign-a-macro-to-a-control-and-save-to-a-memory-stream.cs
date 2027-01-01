// Title: Load an XLSM workbook from a stream, attach a macro to an ActiveX CommandButton, and save it to a MemoryStream using Aspose.Cells for .NET
// Common Searches: c# load xlsm workbook from filestream with Aspose.Cells | assign a macro to an ActiveX CommandButton in Excel using Aspose.Cells | save modified workbook to a MemoryStream as xlsm in C# | add ActiveX control to a worksheet programmatically with Aspose.Cells .NET | convert Aspose.Cells workbook to byte array after adding macro
// Tags: load workbook from filestream Aspose.Cells | add ActiveX CommandButton shape Aspose.Cells | assign macro name to ActiveX control C# | save workbook to memory stream XLSM | export workbook to byte array Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.ActiveXControls;

// The example opens an existing XLSM file via a FileStream, creates a Workbook object, inserts an ActiveX CommandButton into the first worksheet, sets its MacroName to "MyMacro", and then saves the updated workbook into a MemoryStream in XLSM format, optionally writing the stream to an output file.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsm";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load workbook from a file stream
            using (FileStream inputStream = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
            {
                Workbook workbook = new Workbook(inputStream);
                Console.WriteLine("Workbook loaded successfully from stream.");

                Worksheet worksheet = workbook.Worksheets[0];

                // Add an ActiveX CommandButton control
                // Signature: AddActiveXControl(ControlType type, int topRow, int top, int leftColumn, int left, int width, int height)
                Shape shape = worksheet.Shapes.AddActiveXControl(
                    ControlType.CommandButton,
                    topRow: 1,      // upper left row index
                    top: 0,         // vertical offset in pixels
                    leftColumn: 1,  // upper left column index
                    left: 0,        // horizontal offset in pixels
                    width: 100,
                    height: 30);

                Console.WriteLine("ActiveX CommandButton added to the worksheet.");

                // Assign macro name to the control
                shape.MacroName = "MyMacro";
                Console.WriteLine($"Macro name \"{shape.MacroName}\" assigned to the control.");

                // Save the modified workbook to a memory stream as XLSM
                using (MemoryStream outputStream = new MemoryStream())
                {
                    workbook.Save(outputStream, SaveFormat.Xlsm);
                    Console.WriteLine($"Workbook saved to memory stream (length = {outputStream.Length} bytes).");

                    // Optionally write the memory stream to a physical file
                    File.WriteAllBytes("output.xlsm", outputStream.ToArray());
                    Console.WriteLine("Output file \"output.xlsm\" written successfully.");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
