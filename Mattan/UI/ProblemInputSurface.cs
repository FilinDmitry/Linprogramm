using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Mattan.Services;

namespace Mattan.UI
{
    public class ProblemInputSurface : IProblemInputTarget
    {
        private readonly Panel _objective;
        private readonly Panel _constraints;

        public ProblemInputSurface(Panel objective, Panel constraints)
        {
            _objective = objective;
            _constraints = constraints;
        }
        public void SetSign(int row, string sign)
        {
            var cb = SignBox(row);
            if (cb == null) return;
            int index = cb.Items.IndexOf(sign);
            if (index >= 0) cb.SelectedIndex = index;
        }

        public void SetMinMax(bool isMax)
        {
            var cb = MinMaxBox();
            if (cb != null) cb.SelectedIndex = isMax ? 1 : 0;
        }

        public bool IsMax => MinMaxBox()?.SelectedIndex == 1;

        public string GetObjectiveText(int i) => ObjectiveBox(i)?.Text;
        public void SetObjective(int i, string text) { var tb = ObjectiveBox(i); if (tb != null) tb.Text = text; }

        public string GetConstraintText(int row, int col) => ConstraintBox(row, col)?.Text;
        public void SetConstraint(int row, int col, string text) { var tb = ConstraintBox(row, col); if (tb != null) tb.Text = text; }

        public string GetRhsText(int row) => RhsBox(row)?.Text;
        public void SetRhs(int row, string text) { var tb = RhsBox(row); if (tb != null) tb.Text = text; }

        public string GetSign(int row) => SignBox(row)?.SelectedItem?.ToString();

        public void Clear()
        {
            foreach (var tb in Descendants(_objective).OfType<TextBox>())
                tb.Text = "0";

            foreach (var tb in Descendants(_constraints).OfType<TextBox>())
                tb.Text = "0";

            foreach (var cb in Descendants(_constraints).OfType<ComboBox>())
                cb.SelectedIndex = 0;
        }

        private TextBox ObjectiveBox(int i) =>
            Descendants(_objective).OfType<TextBox>().FirstOrDefault(c => TagIs(c, $"Obj_{i}"));

        private ComboBox MinMaxBox() =>
            Descendants(_objective).OfType<ComboBox>().FirstOrDefault(c => TagIs(c, "MinMax"));

        private TextBox ConstraintBox(int r, int c) =>
            Descendants(_constraints).OfType<TextBox>().FirstOrDefault(t => TagIs(t, $"Cons_{r}_{c}"));

        private ComboBox SignBox(int r) =>
            Descendants(_constraints).OfType<ComboBox>().FirstOrDefault(c => TagIs(c, $"Sign_{r}"));

        private TextBox RhsBox(int r) =>
            Descendants(_constraints).OfType<TextBox>().FirstOrDefault(t => TagIs(t, $"RHS_{r}"));

        private static IEnumerable<UIElement> Descendants(DependencyObject parent)
        {
            if (parent == null) yield break;
            foreach (object child in LogicalTreeHelper.GetChildren(parent))
            {
                if (child is UIElement element)
                {
                    yield return element;
                    foreach (var nested in Descendants(element))
                        yield return nested;
                }
            }
        }

        private static bool TagIs(FrameworkElement element, string tag) =>
            string.Equals(element.Tag?.ToString(), tag, StringComparison.Ordinal);
    }
}
