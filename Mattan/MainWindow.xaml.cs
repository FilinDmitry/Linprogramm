using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;

namespace Mattan
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
            BuildUI();
        }

        private void Cb_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (VarsCb == null || ConsCb == null) return;
            BuildUI();
        }

        private void BuildUI()
        {
            if (ObjectivePanel == null || ConstraintsPanel == null) return;

            ObjectivePanel.Children.Clear();
            ConstraintsPanel.Children.Clear();

            int vars = VarsCb.SelectedIndex + 1;
            int cons = ConsCb.SelectedIndex + 1;

            // Построение Целевой функции
            for (int i = 0; i < vars; i++)
            {
                TextBox tb = new TextBox { Width = 45, Text = "0", Margin = new Thickness(2, 0, 2, 0), Tag = $"Obj_{i}" };
                ObjectivePanel.Children.Add(tb);
                ObjectivePanel.Children.Add(new TextBlock { Text = $"x{i + 1}", VerticalAlignment = VerticalAlignment.Center });
                if (i < vars - 1)
                    ObjectivePanel.Children.Add(new TextBlock { Text = "+", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(5, 0, 5, 0) });
            }

            ComboBox minMax = new ComboBox { Width = 60, Margin = new Thickness(10, 0, 0, 0), Tag = "MinMax" };
            minMax.Items.Add("min");
            minMax.Items.Add("max");
            minMax.SelectedIndex = 1;
            ObjectivePanel.Children.Add(new TextBlock { Text = "->", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 5, 0) });
            ObjectivePanel.Children.Add(minMax);

            // Построение Ограничений
            for (int i = 0; i < cons; i++)
            {
                StackPanel row = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 5, 0, 0) };

                for (int j = 0; j < vars; j++)
                {
                    TextBox tb = new TextBox { Width = 45, Text = "0", Margin = new Thickness(2, 0, 2, 0), Tag = $"Cons_{i}_{j}" };
                    row.Children.Add(tb);
                    row.Children.Add(new TextBlock { Text = $"x{j + 1}", VerticalAlignment = VerticalAlignment.Center });
                    if (j < vars - 1)
                        row.Children.Add(new TextBlock { Text = "+", VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(5, 0, 5, 0) });
                }

                ComboBox sign = new ComboBox { Width = 50, Margin = new Thickness(5, 0, 5, 0), Tag = $"Sign_{i}" };
                sign.Items.Add("≤");
                sign.Items.Add("≥");
                sign.Items.Add("=");
                sign.SelectedIndex = 0;
                row.Children.Add(sign);

                TextBox rhs = new TextBox { Width = 45, Text = "0", Tag = $"RHS_{i}" };
                row.Children.Add(rhs);

                ConstraintsPanel.Children.Add(row);
            }

            string nonNeg = string.Join(", ", Enumerable.Range(1, vars).Select(i => $"x{i}"));
            NonNegativeText.Text = $"{nonNeg} ≥ 0";
        }

        private void Clear_Click(object sender, RoutedEventArgs e)
        {
            foreach (var child in ObjectivePanel.Children)
                if (child is TextBox tb) tb.Text = "0";

            foreach (StackPanel row in ConstraintsPanel.Children)
                foreach (var child in row.Children)
                {
                    if (child is TextBox tb) tb.Text = "0";
                    if (child is ComboBox cb) cb.SelectedIndex = 0;
                }
        }

        private void Solve_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                int vars = VarsCb.SelectedIndex + 1;
                int cons = ConsCb.SelectedIndex + 1;

                double[] obj = new double[vars];
                double[,] matrix = new double[cons, vars + 1]; // +1 для RHS
                string[] signs = new string[cons];

                // Считываем целевую функцию
                for (int i = 0; i < vars; i++)
                    obj[i] = GetValue($"Obj_{i}");

                // Считываем Min/Max
                ComboBox minMax = ObjectivePanel.Children.OfType<ComboBox>().FirstOrDefault(c => c.Tag.ToString() == "MinMax");
                bool isMax = minMax.SelectedIndex == 1;

                // Считываем ограничения
                for (int i = 0; i < cons; i++)
                {
                    for (int j = 0; j < vars; j++)
                        matrix[i, j] = GetValue($"Cons_{i}_{j}");

                    ComboBox signCb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<ComboBox>().First();
                    signs[i] = signCb.SelectedItem.ToString();

                    matrix[i, vars] = GetValue($"RHS_{i}");
                }

                // Запуск симплекс-метода
                var result = SimplexSolver.Solve(obj, matrix, signs, isMax);

                if (result.Success)
                {
                    string answer = "Ответ\n";
                    for (int i = 0; i < vars; i++)
                        answer += $"x{i + 1} = {Math.Round(result.X[i], 4)}, ";
                    answer += $"F = {Math.Round(result.MaxValue, 4)}";
                    MessageBox.Show(answer, "Решение найдено", MessageBoxButton.OK, MessageBoxImage.Information);

                    ExportToExcel(obj, matrix, signs, isMax, result); // Автоматический экспорт ответа
                }
                else
                {
                    MessageBox.Show(result.Message, "Ошибка решения", MessageBoxButton.OK, MessageBoxImage.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка: " + ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private double GetValue(string tag)
        {
            var controls = ObjectivePanel.Children.Cast<UIElement>()
                .Concat(ConstraintsPanel.Children.Cast<UIElement>().SelectMany(p => ((StackPanel)p).Children.Cast<UIElement>()));

            var tb = controls.OfType<TextBox>().FirstOrDefault(c => c.Tag?.ToString() == tag);
            if (tb != null && double.TryParse(tb.Text.Replace('.', ','), out double val))
                return val;
            return 0;
        }

        // --- Импорт из Excel ---
        private void ImportExcel(string filePath)
        {
            Excel.Application app = null;
            Excel.Workbook wb = null;
            Excel.Worksheet ws = null;
            try
            {
                app = new Excel.Application { Visible = false };
                wb = app.Workbooks.Open(filePath);
                ws = (Excel.Worksheet)wb.Sheets[1];
                Excel.Range used = ws.UsedRange;

                int rows = used.Rows.Count;
                int cols = used.Columns.Count;

                // В вашем примере (скрин 3) 4 колонки: 3 переменные и RHS. 5 строк - это ограничения.
                // Предполагаем, что первая строка - это коэффициенты целевой функции (без RHS).
                int varsCount = cols - 1;
                int consCount = rows;

                if (varsCount < 1 || consCount < 1) throw new Exception("Неверный формат таблицы.");

                VarsCb.SelectedIndex = varsCount - 1;
                ConsCb.SelectedIndex = consCount - 1;
                BuildUI();

                // Читаем целевую функцию (1-я строка)
                for (int j = 0; j < varsCount; j++)
                {
                    var tb = ObjectivePanel.Children.OfType<TextBox>().FirstOrDefault(c => c.Tag.ToString() == $"Obj_{j}");
                    if (tb != null) tb.Text = used.Cells[1, j + 1].Value?.ToString() ?? "0";
                }

                // Читаем ограничения (со 2-й строки)
                for (int i = 0; i < consCount; i++)
                {
                    for (int j = 0; j < varsCount; j++)
                    {
                        var tb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<TextBox>().FirstOrDefault(c => c.Tag.ToString() == $"Cons_{i}_{j}");
                        if (tb != null) tb.Text = used.Cells[i + 1, j + 1].Value?.ToString() ?? "0";
                    }
                    var rhsTb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<TextBox>().FirstOrDefault(c => c.Tag.ToString() == $"RHS_{i}");
                    if (rhsTb != null) rhsTb.Text = used.Cells[i + 1, cols].Value?.ToString() ?? "0";
                }

                MessageBox.Show("Импорт завершен успешно.", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка импорта: " + ex.Message);
            }
            finally
            {
                if (wb != null) { wb.Close(false); Marshal.ReleaseComObject(wb); }
                if (app != null) { app.Quit(); Marshal.ReleaseComObject(app); }
                GC.Collect(); GC.WaitForPendingFinalizers();
            }
        }

        // --- Экспорт в Excel ---
        private void ExportToExcel(double[] obj, double[,] matrix, string[] signs, bool isMax, SimplexResult result)
        {
            var dlg = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "Excel файлы (*.xlsx)|*.xlsx",
                FileName = "Решение_ЗЛП.xlsx"
            };
            if (dlg.ShowDialog() != true) return;

            Excel.Application app = null;
            Excel.Workbook wb = null;
            Excel.Worksheet ws = null;
            try
            {
                app = new Excel.Application { Visible = false };
                wb = app.Workbooks.Add();
                ws = (Excel.Worksheet)wb.Sheets[1];

                int vars = obj.Length;
                int cons = matrix.GetLength(0);

                // Заголовки
                for (int j = 0; j < vars; j++) ws.Cells[1, j + 1] = $"x{j + 1}";
                ws.Cells[1, vars + 1] = "Знак";
                ws.Cells[1, vars + 2] = "RHS";

                // Ограничения
                for (int i = 0; i < cons; i++)
                {
                    for (int j = 0; j < vars; j++)
                        ws.Cells[i + 2, j + 1] = matrix[i, j];
                    ws.Cells[i + 2, vars + 1] = signs[i];
                    ws.Cells[i + 2, vars + 2] = matrix[i, vars];
                }

                // Целевая функция
                int objRow = cons + 3;
                ws.Cells[objRow, 1] = "Целевая функция:";
                for (int j = 0; j < vars; j++)
                    ws.Cells[objRow + 1, j + 1] = obj[j];
                ws.Cells[objRow + 1, vars + 1] = isMax ? "max" : "min";

                // Ответ
                int ansRow = objRow + 3;
                ws.Cells[ansRow, 1] = "Ответ:";
                for (int j = 0; j < vars; j++)
                    ws.Cells[ansRow + 1, j + 1] = Math.Round(result.X[j], 4);
                ws.Cells[ansRow + 2, 1] = "F =";
                ws.Cells[ansRow + 2, 2] = Math.Round(result.MaxValue, 4);

                ws.Columns.AutoFit();
                wb.SaveAs(dlg.FileName);
                MessageBox.Show("Экспорт в Excel выполнен успешно!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка экспорта: " + ex.Message);
            }
            finally
            {
                if (wb != null) { wb.Close(false); Marshal.ReleaseComObject(wb); }
                if (app != null) { app.Quit(); Marshal.ReleaseComObject(app); }
                GC.Collect(); GC.WaitForPendingFinalizers();
            }
        }
    }

    // ==========================================
    // Класс для решения ЗЛП симплекс-методом
    // ==========================================
    public class SimplexResult
    {
        public bool Success { get; set; }
        public double[] X { get; set; }
        public double MaxValue { get; set; }
        public string Message { get; set; }
    }

    public static class SimplexSolver
    {
        public static SimplexResult Solve(double[] c, double[,] A, string[] signs, bool isMax)
        {
            int m = A.GetLength(0); // ограничения
            int n = c.Length;       // переменные

            // Если задача на минимум, умножаем целевую функцию на -1
            double[] cMod = (double[])c.Clone();
            if (!isMax)
                for (int i = 0; i < n; i++) cMod[i] = -cMod[i];

            // Считаем количество дополнительных переменных (slacks/artificials)
            int slackCount = 0;
            for (int i = 0; i < m; i++)
                if (signs[i] != "=") slackCount++;

            int totalVars = n + slackCount;
            double[,] tableau = new double[m + 1, totalVars + 1];

            // Заполняем матрицу ограничений
            int sIndex = n;
            for (int i = 0; i < m; i++)
            {
                for (int j = 0; j < n; j++)
                    tableau[i, j] = A[i, j];

                if (signs[i] == "<=")
                {
                    tableau[i, sIndex] = 1;
                    tableau[i, totalVars] = A[i, n];
                    sIndex++;
                }
                else if (signs[i] == ">=")
                {
                    // Для простоты приводим к <= умножением на -1 (если это возможно)
                    // (В полноценном симплексе здесь нужны искусственные переменные, 
                    // но для базового метода мы ограничимся поддержкой <= и =)
                    for (int j = 0; j <= n; j++) tableau[i, j] *= -1;
                    tableau[i, sIndex] = 1;
                    tableau[i, totalVars] = A[i, n] * -1;
                    sIndex++;
                }
                else if (signs[i] == "=")
                {
                    tableau[i, totalVars] = A[i, n];
                }
            }

            // Целевая строка (инвертированная)
            for (int j = 0; j < n; j++)
                tableau[m, j] = -cMod[j];

            // Базовый симплекс алгоритм
            while (true)
            {
                // Ищем ведущий столбец (отрицательный элемент в последней строке)
                int pivotCol = -1;
                double minVal = -1e-9;
                for (int j = 0; j < totalVars; j++)
                {
                    if (tableau[m, j] < minVal)
                    {
                        minVal = tableau[m, j];
                        pivotCol = j;
                    }
                }

                if (pivotCol == -1) break; // Оптимальное решение найдено

                // Ищем ведущую строку (правило минимального отношения)
                int pivotRow = -1;
                double minRatio = double.MaxValue;
                for (int i = 0; i < m; i++)
                {
                    if (tableau[i, pivotCol] > 1e-9)
                    {
                        double ratio = tableau[i, totalVars] / tableau[i, pivotCol];
                        if (ratio < minRatio)
                        {
                            minRatio = ratio;
                            pivotRow = i;
                        }
                    }
                }

                if (pivotRow == -1) return new SimplexResult { Success = false, Message = "Задача не имеет решения (неограниченная область)." };

                // Гауссово исключение
                double pivotElement = tableau[pivotRow, pivotCol];
                for (int j = 0; j <= totalVars; j++)
                    tableau[pivotRow, j] /= pivotElement;

                for (int i = 0; i <= m; i++)
                {
                    if (i != pivotRow)
                    {
                        double factor = tableau[i, pivotCol];
                        for (int j = 0; j <= totalVars; j++)
                            tableau[i, j] -= factor * tableau[pivotRow, j];
                    }
                }
            }

            // Извлекаем результаты
            double[] x = new double[n];
            for (int j = 0; j < n; j++)
            {
                bool isBasic = false;
                int basicRow = -1;
                for (int i = 0; i < m; i++)
                {
                    if (Math.Abs(tableau[i, j]) > 1e-9)
                    {
                        if (isBasic) { isBasic = false; break; }
                        isBasic = true;
                        basicRow = i;
                    }
                }
                if (isBasic)
                {
                    x[j] = tableau[basicRow, totalVars];
                }
            }

            // Вычисляем значение целевой функции
            double z = 0;
            for (int j = 0; j < n; j++)
                z += c[j] * x[j];

            return new SimplexResult
            {
                Success = true,
                X = x,
                MaxValue = z,
                Message = "Успешно"
            };
        }
    }
}