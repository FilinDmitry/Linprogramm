using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace Mattan.UI
{
    /// <summary>
    /// Строит панели ввода: подписи x1..xn вынесены в шапку над столбцами полей.
    /// Все гриды имеют одинаковую суммарную ширину, поэтому при центрировании
    /// их колонки переменных совпадают попиксельно.
    /// </summary>
    public static class InputPanelBuilder
    {
        private const double VarColumnWidth = 49;    // TextBox 45 + отступы 2+2
        private const double PlusColumnWidth = 26;
        private const double SignColumnWidth = 60;   // ComboBox 50 + отступы 5+5
        private const double RhsColumnWidth = 49;    // TextBox 45 + отступы 2+2
        private const double TrailingWidth = SignColumnWidth + RhsColumnWidth; // 109

        // Замыкание целевой функции: стрелка + min/max, суммарно те же 109 px.
        private const double ArrowColumnWidth = 36;
        private const double MinMaxColumnWidth = TrailingWidth - ArrowColumnWidth; // 73

        public static void Build(Panel objectivePanel, Panel constraintsPanel,
                                  int vars, int cons)
        {
            objectivePanel.Children.Clear();
            constraintsPanel.Children.Clear();

            objectivePanel.Children.Add(BuildObjective(vars));

            constraintsPanel.Children.Add(BuildConstraintHeader(vars));
            for (int i = 0; i < cons; i++)
                constraintsPanel.Children.Add(BuildConstraintRow(vars, i));


        }

        private static Grid BuildObjective(int vars)
        {
            var grid = CreateGrid();
            AddVariableColumns(grid, vars);

            // Замыкающие колонки: суммарно ровно SignColumnWidth + RhsColumnWidth,
            // чтобы ширина грида совпадала с гридами ограничений.
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(ArrowColumnWidth) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(MinMaxColumnWidth) });

            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // шапка x1..xn
            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto }); // поля

            int col = 0;
            for (int j = 0; j < vars; j++)
            {
                if (j > 0) col++; // пропускаем столбец с "+"
                AddChild(grid, CenteredLabel($"x{j + 1}"), col, 0);
                AddChild(grid, CreateBox($"Obj_{j}"), col, 1);
                col++;
            }

            col = 1;
            for (int j = 1; j < vars; j++)
            {
                AddChild(grid, CenteredLabel("+"), col, 1);
                col += 2;
            }

            AddChild(grid, CenteredLabel("->"), grid.ColumnDefinitions.Count - 2, 1);

            var minMax = new ComboBox
            {
                Width = 60,
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center,
                Tag = "MinMax",
                ItemsSource = new[] { "min", "max" },
                SelectedIndex = 1
            };
            AddChild(grid, minMax, grid.ColumnDefinitions.Count - 1, 1);

            return grid;
        }

        private static Grid BuildConstraintHeader(int vars)
        {
            var grid = CreateGrid();
            AddVariableColumns(grid, vars);

            // Пустые замыкающие колонки — те же, что у строк (знак + b).
            // Без них грид шапки уже грида строк, и центрирование сдвигает подписи.
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(SignColumnWidth) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(RhsColumnWidth) });

            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            AddVariableHeaders(grid, vars);
            return grid;
        }

        private static Grid BuildConstraintRow(int vars, int index)
        {
            var grid = CreateGrid();
            AddVariableColumns(grid, vars);
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(SignColumnWidth) });
            grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(RhsColumnWidth) });
            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            grid.Margin = new Thickness(0, 5, 0, 0);

            int col = 0;
            for (int j = 0; j < vars; j++)
            {
                if (j > 0)
                {
                    AddChild(grid, CenteredLabel("+"), col, 0);
                    col++;
                }
                AddChild(grid, CreateBox($"Cons_{index}_{j}"), col, 0);
                col++;
            }

            var sign = new ComboBox
            {
                Width = 50,
                Margin = new Thickness(5, 0, 5, 0),
                VerticalAlignment = VerticalAlignment.Center,
                Tag = $"Sign_{index}",
                ItemsSource = new[] { "≤", "≥", "=" },
                SelectedIndex = 0
            };
            AddChild(grid, sign, grid.ColumnDefinitions.Count - 2, 0);
            AddChild(grid, CreateBox($"RHS_{index}"), grid.ColumnDefinitions.Count - 1, 0);

            return grid;
        }

        private static void AddVariableColumns(Grid grid, int vars)
        {
            for (int j = 0; j < vars; j++)
            {
                if (j > 0)
                    grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(PlusColumnWidth) });
                grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(VarColumnWidth) });
            }
        }

        private static void AddVariableHeaders(Grid grid, int vars)
        {
            int col = 0;
            for (int j = 0; j < vars; j++)
            {
                if (j > 0) col++;
                AddChild(grid, CenteredLabel($"x{j + 1}"), col, 0);
                col++;
            }
        }

        private static Grid CreateGrid() =>
            new Grid { HorizontalAlignment = HorizontalAlignment.Center };

        private static TextBox CreateBox(string tag) =>
            new TextBox { Width = 45, Text = "", Margin = new Thickness(2, 0, 2, 0), Tag = tag };

        private static TextBlock CenteredLabel(string value) =>
            new TextBlock { Text = value, HorizontalAlignment = HorizontalAlignment.Center };

        private static void AddChild(Grid grid, UIElement child, int column, int row)
        {
            Grid.SetColumn(child, column);
            Grid.SetRow(child, row);
            grid.Children.Add(child);
        }


    }
}
