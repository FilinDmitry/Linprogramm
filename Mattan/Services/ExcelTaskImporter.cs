using System;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace Mattan.Services
{
    public interface IProblemInputTarget
    {
        void SetObjective(int index, string text);
        void SetConstraint(int row, int col, string text);
        void SetSign(int row, string sign);
        void SetRhs(int row, string text);
        void SetMinMax(bool isMax);
    }

    public class ExcelImportResult
    {
        public int Variables { get; set; }
        public int Constraints { get; set; }
    }

    public class ExcelTaskImporter
    {
        public const int MaxVariables = 6;
        public const int MaxConstraints = 6;

        public ExcelImportResult Import(string filePath, IProblemInputTarget target,
                                        Action<int, int> resizeInput)
        {
            Excel.Application app = null;
            Excel.Workbook wb = null;
            Excel.Worksheet ws = null;
            Excel.Range used = null;
            try
            {
                app = new Excel.Application { Visible = false };
                wb = app.Workbooks.Open(filePath);
                ws = (Excel.Worksheet)wb.Sheets[1];
                used = ws.UsedRange;

                ExcelImportResult info = IsTableFormat(used)
                    ? ReadTable(used, target, resizeInput)
                    : ReadPlain(used, target, resizeInput);

                return info;
            }
            finally
            {
                if (used != null) Marshal.ReleaseComObject(used);
                if (ws != null) Marshal.ReleaseComObject(ws);
                if (wb != null) { wb.Close(false); Marshal.ReleaseComObject(wb); }
                if (app != null) { app.Quit(); Marshal.ReleaseComObject(app); }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }


        private static bool IsTableFormat(Excel.Range used)
        {
            for (int c = 1; c <= Math.Min(used.Columns.Count, 3); c++)
            {
                object value = used.Cells[1, c].Value;
                if (value is string s && double.TryParse(s.Trim(), out _) == false)
                    return true;
            }
            return false;
        }

        private static ExcelImportResult ReadTable(Excel.Range used, IProblemInputTarget target,
                                                   Action<int, int> resizeInput)
        {
            int rows = used.Rows.Count;
            int cols = used.Columns.Count;

  
            int varsCount = 0;
            for (int c = 2; c <= cols; c++)
            {
                string header = CellText(used, 1, c).Trim().ToLowerInvariant();
                if (header.StartsWith("x")) varsCount++;
                else break;
            }
            if (varsCount < 1)
                throw new InvalidOperationException("В первой строке не найдена шапка со столбцами x1..xn.");


            int signCol = varsCount + 2;
            int rhsCol = varsCount + 3;
            for (int c = varsCount + 2; c <= cols; c++)
            {
                string header = CellText(used, 1, c).Trim().ToLowerInvariant();
                if (header.Contains("зн")) signCol = c;
                else if (header == "b" || header.Contains("прав")) rhsCol = c;
            }
            if (rhsCol > cols)
                throw new InvalidOperationException("В таблице не хватает столбца с правой частью (b).");


            int objRow = 2;
            for (int r = 2; r <= rows; r++)
            {
                string label = CellText(used, r, 1).Trim().ToLowerInvariant();
                if (label == "f" || label.StartsWith("ц") || label.StartsWith("цел")) { objRow = r; break; }
            }

            bool? isMax = null;
            string minMaxText = CellText(used, objRow, signCol) + CellText(used, objRow, rhsCol);
            isMax = ParseMinMax(minMaxText);


            int consCount = rows - objRow;
            if (consCount < 1)
                throw new InvalidOperationException("После строки целевой функции нет ни одного ограничения.");
            if (varsCount > MaxVariables || consCount > MaxConstraints)
                throw new InvalidOperationException(
                    $"Интерфейс поддерживает максимум {MaxVariables} переменных и {MaxConstraints} ограничений. Расширьте списки в XAML, если нужно больше.");

            resizeInput(varsCount, consCount);
            if (isMax.HasValue) target.SetMinMax(isMax.Value);

            for (int j = 0; j < varsCount; j++)
                target.SetObjective(j, CellText(used, objRow, j + 2));

            for (int i = 0; i < consCount; i++)
            {
                int r = objRow + 1 + i;
                for (int j = 0; j < varsCount; j++)
                    target.SetConstraint(i, j, CellText(used, r, j + 2));

                target.SetSign(i, NormalizeSign(CellText(used, r, signCol)));
                target.SetRhs(i, CellText(used, r, rhsCol));
            }

            return new ExcelImportResult { Variables = varsCount, Constraints = consCount };
        }

        private static string NormalizeSign(string text)
        {
            string t = (text ?? "").Trim();
            if (t == "≤" || t == "<=" || t == "<") return "≤";
            if (t == "≥" || t == ">=" || t == ">") return "≥";
            if (t == "=" || t == "==") return "=";
            throw new InvalidOperationException($"Неизвестный знак ограничения: «{t}».");
        }

        private static bool ParseMinMax(string text)
        {
            string t = (text ?? "").Trim().ToLowerInvariant();
            if (t.Contains("max") || t.Contains("макс")) return true;
            if (t.Contains("min") || t.Contains("мин")) return false;
            throw new InvalidOperationException("В строке целевой функции не найдено направление (max или min).");
        }


        private static ExcelImportResult ReadPlain(Excel.Range used, IProblemInputTarget target,
                                                   Action<int, int> resizeInput)
        {
            int cols = used.Columns.Count;
            int rows = used.Rows.Count;
            int varsCount = cols - 1;
            int consCount = rows - 1;

            if (varsCount < 1 || consCount < 1)
                throw new InvalidOperationException(
                    "Таблица пуста или имеет неверный формат (нужен хотя бы 1 ограничение и 1 переменная).");
            if (varsCount > MaxVariables || consCount > MaxConstraints)
                throw new InvalidOperationException(
                    $"Интерфейс поддерживает максимум {MaxVariables} переменных и {MaxConstraints} ограничений. Расширьте списки в XAML, если нужно больше.");

            resizeInput(varsCount, consCount);

            for (int j = 0; j < varsCount; j++)
                target.SetObjective(j, CellText(used, 1, j + 1));

            for (int i = 0; i < consCount; i++)
            {
                for (int j = 0; j < varsCount; j++)
                    target.SetConstraint(i, j, CellText(used, i + 2, j + 1));
                target.SetRhs(i, CellText(used, i + 2, cols));
            }

            return new ExcelImportResult { Variables = varsCount, Constraints = consCount };
        }

        private static string CellText(Excel.Range used, int row, int col) =>
            used.Cells[row, col].Value?.ToString() ?? "";
    }
}
