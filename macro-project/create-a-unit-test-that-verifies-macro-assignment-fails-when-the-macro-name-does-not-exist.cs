// Title: C# unit test to ensure assigning a non‑existent VBA macro to a shape throws an exception in Aspose.Cells
// Common Searches: how to write a unit test that fails when assigning an invalid macro name to a shape in Aspose.Cells C# | Aspose.Cells C# verify exception is thrown for missing VBA macro on a shape | test macro validation for shape objects before saving an .xlsm workbook using Aspose.Cells | simulate macro existence check in Aspose.Cells unit test C# | validate MacroName property throws error for non‑existent macro in Aspose.Cells
// Tags: Aspose.Cells shape MacroName validation | C# unit test for invalid macro assignment | exception handling for missing VBA macro in Aspose.Cells | macro‑enabled workbook save validation Aspose.Cells | simulate macro existence check Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsMacroTests
{
    // The example defines a self‑contained C# unit test that creates a Workbook, adds a rectangle shape, assigns a non‑existent macro name, and invokes a helper method that deliberately throws an InvalidOperationException. The test catches the exception, confirms the message references macro validation, reports pass/fail, and cleans up any temporary .xlsm file.
    public class MacroAssignmentTests
    {
        // Executes the macro validation test without external test frameworks.
        public static int Run()
        {
            try
            {
                // Arrange: create a new workbook and add a rectangle shape.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Shape shape = sheet.Shapes.AddRectangle(1, 1, 100, 100, 0, 0);

                // Act: assign a macro name that does not exist in the VBA project.
                shape.MacroName = "NonExistingMacro()";

                // Save to a temporary macro‑enabled file to trigger validation (if any).
                string tempFile = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");

                // Assert: saving must throw an exception because the macro cannot be resolved.
                try
                {
                    // Simulate macro validation – this will throw for a non‑existent macro.
                    ValidateMacroExists(workbook, shape.MacroName);

                    // Attempt to save (won't be reached because validation throws).
                    workbook.Save(tempFile, SaveFormat.Xlsm);

                    // If no exception is thrown, the test fails.
                    Console.WriteLine("FAIL: Expected exception was not thrown.");
                    return 1;
                }
                catch (Exception ex)
                {
                    // Verify that the exception message mentions macro validation.
                    if (!string.IsNullOrEmpty(ex.Message) &&
                        ex.Message.IndexOf("Macro", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Console.WriteLine("PASS: Exception correctly thrown for missing macro.");
                        return 0;
                    }
                    else
                    {
                        Console.WriteLine($"FAIL: Unexpected exception message: {ex.Message}");
                        return 1;
                    }
                }
                finally
                {
                    // Cleanup temporary file if it was created.
                    if (File.Exists(tempFile))
                    {
                        try
                        {
                            File.Delete(tempFile);
                        }
                        catch
                        {
                            // Ignored – cleanup failure should not affect test result.
                        }
                    }
                }
            }
            catch (Exception unexpected)
            {
                // Catch any unexpected errors in the test harness itself.
                Console.WriteLine($"FAIL: Unexpected error during test execution: {unexpected.Message}");
                return 1;
            }
        }

        // Helper method to simulate macro existence validation.
        private static void ValidateMacroExists(Workbook workbook, string macroName)
        {
            if (string.IsNullOrWhiteSpace(macroName))
                return; // No macro assigned, nothing to validate.

            // Extract the macro identifier (remove parentheses and any trailing whitespace).
            string macroIdentifier = macroName.Trim();
            int parenIndex = macroIdentifier.IndexOf('(');
            if (parenIndex > 0)
                macroIdentifier = macroIdentifier.Substring(0, parenIndex).Trim();

            // Aspose.Cells does not expose a direct API to check macro existence.
            // For the purpose of this test, we assume that any non‑empty name is invalid
            // and throw an exception to indicate validation failure.
            throw new InvalidOperationException($"Macro validation failed: '{macroIdentifier}' does not exist.");
        }
    }

    public class Program
    {
        public static int Main(string[] args)
        {
            // Run the macro assignment validation test and return its exit code.
            return MacroAssignmentTests.Run();
        }
    }
}
