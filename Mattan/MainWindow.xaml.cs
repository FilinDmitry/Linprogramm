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
        private SimplexResult lastResult = null;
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
        private void ImportBtn_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Excel файлы (*.xlsx;*.xls)|*.xlsx;*.xls",
                Title = "Выберите файл с задачей"
            };
            if (dlg.ShowDialog() != true) return;

            Excel.Application app = null;
            Excel.Workbook wb = null;
            Excel.Worksheet ws = null;
            Excel.Range used = null;

            try
            {
                app = new Excel.Application { Visible = false };
                wb = app.Workbooks.Open(dlg.FileName);
                ws = (Excel.Worksheet)wb.Sheets[1];
                used = ws.UsedRange;

                int rows = used.Rows.Count;
                int cols = used.Columns.Count;

                // 1. Определяем размерность
                // Последний столбец всегда содержит правую часть (RHS), поэтому переменных = cols - 1
                int varsCount = cols - 1;
                // Первая строка - это целевая функция, поэтому ограничений = rows - 1
                int consCount = rows - 1;

                if (varsCount < 1 || consCount < 1)
                    throw new Exception("Таблица пуста или имеет неверный формат (нужен хотя бы 1 ограничение и 1 переменная).");

                // Проверка на лимиты интерфейса (в XAML у нас сейчас максимум 6)
                if (varsCount > 6 || consCount > 6)
                    throw new Exception("Интерфейс поддерживает максимум 6 переменных и 6 ограничений. Расширьте списки в XAML, если нужно больше.");

                // Устанавливаем размерность в ComboBox и перестраиваем UI
                VarsCb.SelectedIndex = varsCount - 1;
                ConsCb.SelectedIndex = consCount - 1;
                BuildUI();

                // 2. Читаем целевую функцию (1-я строка)
                for (int j = 0; j < varsCount; j++)
                {
                    var tb = ObjectivePanel.Children.OfType<TextBox>().FirstOrDefault(c => c.Tag?.ToString() == $"Obj_{j}");
                    if (tb != null)
                        tb.Text = used.Cells[1, j + 1].Value?.ToString() ?? "0";
                }

                // 3. Читаем ограничения (со 2-й строки по последнюю)
                for (int i = 0; i < consCount; i++)
                {
                    // Читаем коэффициенты при переменных (столбцы A, B, C...)
                    for (int j = 0; j < varsCount; j++)
                    {
                        var tb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<TextBox>()
                            .FirstOrDefault(c => c.Tag?.ToString() == $"Cons_{i}_{j}");

                        // Обратите внимание на [i + 2], так как первая строка в Excel (индекс 1) - это целевая функция
                        if (tb != null)
                            tb.Text = used.Cells[i + 2, j + 1].Value?.ToString() ?? "0";
                    }

                    // Читаем правую часть (RHS) - последний столбец (D)
                    var rhsTb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<TextBox>()
                        .FirstOrDefault(c => c.Tag?.ToString() == $"RHS_{i}");

                    if (rhsTb != null)
                        rhsTb.Text = used.Cells[i + 2, cols].Value?.ToString() ?? "0";

                    // Знаки ограничений (<=, >=, =) в Excel не указаны, поэтому по умолчанию оставляем "<="
                    // (При необходимости их можно поменять вручную в интерфейсе после импорта)
                }

                MessageBox.Show($"Успешно импортировано:\nПеременных: {varsCount}\nОграничений: {consCount}",
                                "Импорт завершен", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка импорта: " + ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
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
        private void ExportBtn_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "Excel файлы (*.xlsx)|*.xlsx",
                Title = "Сохранить задачу и решение",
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

                int vars = VarsCb.SelectedIndex + 1;
                int cons = ConsCb.SelectedIndex + 1;

                // 1. Выгружаем целевую функцию
                ws.Cells[1, 1] = "Целевая функция:";
                for (int j = 0; j < vars; j++)
                {
                    var tb = ObjectivePanel.Children.OfType<TextBox>().FirstOrDefault(c => c.Tag?.ToString() == $"Obj_{j}");
                    ws.Cells[1, j + 2] = tb?.Text ?? "0";
                }

                ComboBox minMax = ObjectivePanel.Children.OfType<ComboBox>().FirstOrDefault(c => c.Tag?.ToString() == "MinMax");
                ws.Cells[1, vars + 2] = minMax?.SelectedItem?.ToString() ?? "max";

                // 2. Выгружаем ограничения
                ws.Cells[3, 1] = "Ограничения:";
                for (int i = 0; i < cons; i++)
                {
                    for (int j = 0; j < vars; j++)
                    {
                        var tb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<TextBox>()
                            .FirstOrDefault(c => c.Tag?.ToString() == $"Cons_{i}_{j}");
                        ws.Cells[i + 4, j + 1] = tb?.Text ?? "0";
                    }

                    var signCb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<ComboBox>().First();
                    ws.Cells[i + 4, vars + 1] = signCb.SelectedItem?.ToString() ?? "<=";

                    var rhsTb = ConstraintsPanel.Children.OfType<StackPanel>().ElementAt(i).Children.OfType<TextBox>()
                        .FirstOrDefault(c => c.Tag?.ToString() == $"RHS_{i}");
                    ws.Cells[i + 4, vars + 2] = rhsTb?.Text ?? "0";
                }
                int ansRow = cons + 6;
                ws.Cells[ansRow, 1] = "Ответ:";

                if (lastResult != null && lastResult.Success)
                {
                    for (int j = 0; j < vars; j++)
                    {
                        ws.Cells[ansRow + 1, j + 1] = $"x{j + 1} =";
                        ws.Cells[ansRow + 1, j + 2] = Math.Round(lastResult.X[j], 4);
                    }
                    ws.Cells[ansRow + 2, 1] = "F =";
                    ws.Cells[ansRow + 2, 2] = Math.Round(lastResult.MaxValue, 4);
                }
                else
                {
                    ws.Cells[ansRow + 1, 1] = "Задача еще не решена";
                }
                ws.Columns.AutoFit();
                ws.Rows[1].Font.Bold = true;
                ws.Rows[3].Font.Bold = true;
                if (lastResult != null && lastResult.Success) ws.Rows[ansRow].Font.Bold = true;

                wb.SaveAs(dlg.FileName);
                MessageBox.Show("Данные успешно экспортированы в Excel!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка экспорта: " + ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                if (ws != null) Marshal.ReleaseComObject(ws);
                if (wb != null) { wb.Close(false); Marshal.ReleaseComObject(wb); }
                if (app != null) { app.Quit(); Marshal.ReleaseComObject(app); }
                GC.Collect(); GC.WaitForPendingFinalizers();
            }
        }
    }
}