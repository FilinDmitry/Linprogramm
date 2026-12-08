using System;
using System.Runtime.InteropServices;
using Mattan.Models;
using Excel = Microsoft.Office.Interop.Excel;

namespace Mattan.Services
{
    public class ExcelSolutionExporter
    {
        public void Export(string filePath, LinearProblem problem, SimplexResult result)
        {
            Excel.Application app = null;
            Excel.Workbook wb = null;
            Excel.Worksheet ws = null;
            try
            {
                app = new Excel.Application { Visible = false };
                wb = app.Workbooks.Add();
                ws = (Excel.Worksheet)wb.Sheets[1];

                WriteObjective(ws, problem);
                WriteConstraints(ws, problem);
                WriteAnswer(ws, problem, result);

                ws.Columns.AutoFit();
                

                wb.SaveAs(filePath);
            }
            finally
            {
                if (ws != null) Marshal.ReleaseComObject(ws);
                if (wb != null) { wb.Close(false); Marshal.ReleaseComObject(wb); }
                if (app != null) { app.Quit(); Marshal.ReleaseComObject(app); }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static void WriteObjective(Excel.Worksheet ws, LinearProblem p)
        {
            ws.Cells[1, 1] = "Целевая функция:";
            for (int j = 0; j < p.VariableCount; j++)
                ws.Cells[1, j + 2] = p.Objective[j];
            ws.Cells[1, p.VariableCount + 2] = p.IsMax ? "max" : "min";
        }

        private static void WriteConstraints(Excel.Worksheet ws, LinearProblem p)
        {
            ws.Cells[3, 1] = "Ограничения:";
            for (int i = 0; i < p.ConstraintCount; i++)
            {
                for (int j = 0; j < p.VariableCount; j++)
                    ws.Cells[i + 4, j + 1] = p.ConstraintMatrix[i, j];
                ws.Cells[i + 4, p.VariableCount + 1] = p.Signs[i];
                ws.Cells[i + 4, p.VariableCount + 2] = p.RightHandSides[i];
            }
        }

        private static void WriteAnswer(Excel.Worksheet ws, LinearProblem p, SimplexResult result)
        {
            int ansRow = p.ConstraintCount + 6;
            ws.Cells[ansRow, 1] = "Ответ:";

            if (result != null && result.Success)
            {
                for (int j = 0; j < p.VariableCount; j++)
                    ws.Cells[ansRow + 1, j + 1] = $"x{j + 1} = {Math.Round(result.X[j])}";
                ws.Cells[ansRow + 2, 1] = "F =";
                ws.Cells[ansRow + 2, 2] = Math.Round(result.MaxValue, 4);
            }
            else
            {
                ws.Cells[ansRow + 1, 1] = "Задача еще не решена";
            }
        }
    }
}
