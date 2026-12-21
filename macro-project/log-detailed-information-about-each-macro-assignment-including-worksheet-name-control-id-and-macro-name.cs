// Title: Log worksheet macro assignments with control IDs and macro names from shapes in an XLSM file using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells iterate shapes and export macro names to a text file | How to extract shape CreateId and MacroName from an XLSM workbook with Aspose.Cells | Saving macro assignment details (worksheet, control ID, macro) to a log using Aspose.Cells | Aspose.Cells example for logging macro-enabled shape information in .NET | Generate a macro assignment report from an XLSM workbook in C#
// Tags: Aspose.Cells shape macro extraction C# | log macro assignment details to text file | iterate worksheets and shapes in XLSM using Aspose.Cells | retrieve CreateId and MacroName from Aspose.Cells shapes | generate macro assignment report Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace MacroAssignmentLogger
{
    // The example loads a macro‑enabled XLSM workbook (or creates a demo file), walks through each worksheet and its shapes, and for every shape that has a MacroName it writes a line containing the worksheet name, the shape's CreateId (or a placeholder), and the macro name to a text file (MacroAssignmentLog.txt). The log includes a header with generation time and workbook path and a footer, providing a clear report of all macro assignments in the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            string workbookPath;

            if (args.Length > 0 && File.Exists(args[0]))
            {
                workbookPath = args[0];
                Console.WriteLine($"Processing existing workbook: {workbookPath}");
            }
            else
            {
                // Create a demo workbook with a few macro‑assigned shapes
                try
                {
                    workbookPath = CreateDemoWorkbook();
                    Console.WriteLine($"No valid input file supplied. Created demo workbook at: {workbookPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to create demo workbook: {ex.Message}");
                    return;
                }
            }

            // Ensure the workbook file exists before loading
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Workbook file not found: {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (must be macro‑enabled format to retain macro names)
                Workbook workbook = new Workbook(workbookPath);

                // Prepare a log file
                string logFilePath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    "MacroAssignmentLog.txt");

                using (StreamWriter logWriter = new StreamWriter(logFilePath, false))
                {
                    LogHeader(logWriter, workbookPath);

                    // Iterate through all worksheets
                    foreach (Worksheet worksheet in workbook.Worksheets)
                    {
                        // Iterate through all shapes on the worksheet
                        foreach (Shape shape in worksheet.Shapes)
                        {
                            // MacroName is empty for shapes that are not linked to a macro
                            if (!string.IsNullOrEmpty(shape.MacroName))
                            {
                                // CreateId is a Guid; convert to string for logging
                                string controlId = shape.CreateId != Guid.Empty
                                    ? shape.CreateId.ToString()
                                    : "(no CreateId)";

                                string logLine = $"Worksheet: \"{worksheet.Name}\", " +
                                                 $"Control ID: \"{controlId}\", " +
                                                 $"Macro Name: \"{shape.MacroName}\"";

                                Console.WriteLine(logLine);
                                logWriter.WriteLine(logLine);
                            }
                        }
                    }

                    LogFooter(logWriter);
                }

                Console.WriteLine($"Macro assignment details have been written to: {logFilePath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error processing workbook \"{workbookPath}\": {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static void LogHeader(StreamWriter writer, string workbookPath)
        {
            writer.WriteLine("=== Macro Assignment Log ===");
            writer.WriteLine($"Generated on: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            writer.WriteLine($"Workbook: {workbookPath}");
            writer.WriteLine();
            writer.WriteLine("Worksheet, Control ID, Macro Name");
            writer.WriteLine("-----------------------------------");
        }

        /// <summary>
        /// Writes a footer to the log file.
        /// </summary>
        private static void LogFooter(StreamWriter writer)
        {
            writer.WriteLine();
            writer.WriteLine("=== End of Log ===");
        }

        /// <summary>
        /// Creates a demo workbook containing a few shapes with assigned macro names.
        /// The workbook is saved as a macro‑enabled XLSM file.
        /// </summary>
        private static string CreateDemoWorkbook()
        {
            // Initialize a new workbook
            Workbook wb = new Workbook();

            // First worksheet – add two shapes with macros
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Summary";

            // Rectangle shape with macro DoWork()
            Shape rect = ws1.Shapes.AddRectangle(2, 1, 2, 1, 150, 80);
            rect.Name = "RectShape";
            rect.CreateId = Guid.NewGuid();
            rect.MacroName = "DoWork()";

            // Oval shape with macro ShowMessage()
            Shape oval = ws1.Shapes.AddOval(5, 2, 5, 2, 120, 70);
            oval.Name = "OvalShape";
            oval.CreateId = Guid.NewGuid();
            oval.MacroName = "ShowMessage()";

            // Second worksheet – add a shape without a macro (should be ignored)
            Worksheet ws2 = wb.Worksheets.Add("Data");
            Shape line = ws2.Shapes.AddLine(1, 0, 1, 0, 200, 0);
            line.Name = "LineShape";
            line.CreateId = Guid.NewGuid();
            // No MacroName set

            // Third worksheet – add an ActiveX button with a macro
            Worksheet ws3 = wb.Worksheets.Add("Controls");
            Shape btn = ws3.Shapes.AddActiveXControl(
                Aspose.Cells.Drawing.ActiveXControls.ControlType.CommandButton,
                3, 1, 3, 1, 100, 30);
            btn.Name = "CommandButton1";
            btn.CreateId = Guid.NewGuid();
            btn.MacroName = "ButtonClicked()";

            // Save as macro‑enabled workbook
            string demoPath = Path.Combine(Environment.CurrentDirectory, "DemoMacroWorkbook.xlsm");
            wb.Save(demoPath, SaveFormat.Xlsm);
            return demoPath;
        }
    }
}
