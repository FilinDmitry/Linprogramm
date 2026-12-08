using System;
using System.Windows;
using System.Windows.Controls;
using Mattan.Core;
using Mattan.Models;
using Mattan.Services;
using Mattan.UI;

namespace Mattan
{
    public partial class MainWindow : Window
    {
        private ProblemInputSurface _input;
        private SimplexResult _lastResult;

        public MainWindow()
        {
            InitializeComponent();
            _input = new ProblemInputSurface(ObjectivePanel, ConstraintsPanel);
        }

        private int VariableCount => VarsCb.SelectedIndex + 2;
        private int ConstraintCount => ConsCb.SelectedIndex + 2;

        private void Cb_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (VarsCb == null || ConsCb == null || ObjectivePanel == null) return;
            
            BuildUI();
        }

        private void BuildUI() =>
            InputPanelBuilder.Build(ObjectivePanel, ConstraintsPanel,
                                    VariableCount, ConstraintCount);

        private void Clear_Click(object sender, RoutedEventArgs e) => _input.Clear();


        private void Solve_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var problem = InputReader.Read(_input, VariableCount, ConstraintCount);
                var result = SimplexSolver.SolveInteger(problem.Objective, SolverMatrix.WithRhs(problem),
                                                        problem.Signs, problem.IsMax);

                if (result.Success)
                {
                    _lastResult = result;
                    MessageBox.Show(BuildAnswerText(result, problem.VariableCount),
                        "Решение найдено", MessageBoxButton.OK, MessageBoxImage.Information);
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

        private static string BuildAnswerText(SimplexResult result, int vars)
        {
            var answer = "Ответ (целочисленный)\n";
            for (int i = 0; i < vars; i++)
                answer += $"x{i + 1} = {Math.Round(result.X[i])}, ";
            return answer + $"F = {Math.Round(result.MaxValue, 4)}";
        }

        private void ImportBtn_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Excel файлы (*.xlsx;*.xls)|*.xlsx;*.xls",
                Title = "Выберите файл с задачей"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var info = new ExcelTaskImporter().Import(dlg.FileName,
                    resizeInput: (v, c) =>
                    {
                        VarsCb.SelectedIndex = v - 2;
                        ConsCb.SelectedIndex = c - 2;
                        BuildUI();
                    },
                    target: _input);

                
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка импорта: " + ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ExportBtn_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "Excel файлы (*.xlsx)|*.xlsx",
                Title = "Сохранить задачу и решение",
                FileName = "ЗЛП.xlsx"
            };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var problem = InputReader.Read(_input, VariableCount, ConstraintCount);
                new ExcelSolutionExporter().Export(dlg.FileName, problem, _lastResult);
                MessageBox.Show("Данные успешно экспортированы в Excel!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка экспорта: " + ex.Message, "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
