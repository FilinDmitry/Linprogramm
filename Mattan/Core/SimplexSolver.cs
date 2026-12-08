using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Mattan
{
    internal static class SimplexSolver
    {
        public static SimplexResult Solve(double[] c, double[,] A, string[] signs, bool isMax)
        {
            int m = A.GetLength(0);
            int n = c.Length;
            double[] cMod = (double[])c.Clone();
            if (!isMax)
                for (int i = 0; i < n; i++) cMod[i] = -cMod[i];
            int slackCount = 0;
            for (int i = 0; i < m; i++)
                if (signs[i] == "≤" || signs[i] == "<=" || signs[i] == "≥" || signs[i] == ">=")
                    slackCount++;
            int totalVars = n + slackCount;
            double[,] tableau = new double[m + 1, totalVars + 1];
            int[] basis = new int[m];
            int sIndex = n;
            for (int i = 0; i < m; i++)
            {
                for (int j = 0; j < n; j++)
                    tableau[i, j] = A[i, j];
                tableau[i, totalVars] = A[i, n];
                if (signs[i] == "≤" || signs[i] == "<=")
                {
                    tableau[i, sIndex] = 1;
                    basis[i] = sIndex;
                    sIndex++;
                }
                else if (signs[i] == "≥" || signs[i] == ">=")
                {
                    for (int j = 0; j <= totalVars; j++) tableau[i, j] *= -1;
                    tableau[i, sIndex] = 1;
                    basis[i] = sIndex;
                    sIndex++;
                }
                else if (signs[i] == "=")
                {
                    basis[i] = -1;
                }
            }
            for (int j = 0; j < n; j++)
                tableau[m, j] = -cMod[j];
            while (true)
            {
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
                if (pivotCol == -1) break;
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
                if (pivotRow == -1)
                    return new SimplexResult { Success = false, Message = "Задача не имеет решения (неограниченная область)." };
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
                basis[pivotRow] = pivotCol;
            }
            double[] x = new double[n];
            for (int i = 0; i < m; i++)
            {
                if (basis[i] >= 0 && basis[i] < n)
                {
                    x[basis[i]] = tableau[i, totalVars];
                }
            }
            double z = 0;
            for (int j = 0; j < n; j++)
                z += c[j] * x[j];
            return new SimplexResult
            {
                Success = true,
                X = x,
                MaxValue =z,
                Message = "Успешно"
            };
        }
        private const double IntEpsilon = 1e-6;
        private const int MaxNodes = 10000;

        /// <summary>
        /// Целочисленное решение методом ветвей и границ.
        /// LP-релаксации решаются штатным Solve, дробные переменные ветвятся
        /// добавлением ограничений вида x_j ≤ ⌊v⌋ и x_j ≥ ⌊v⌋ + 1.
        /// </summary>
        public static SimplexResult SolveInteger(double[] objective, double[,] matrix, string[] signs, bool isMax)
        {
            int vars = objective.Length;

            var root = Solve(objective, matrix, signs, isMax);
            if (!root.Success)
                return root; // недопустимая задача — LP-ошибка честно возвращается наверх

            double bestValue = isMax ? double.NegativeInfinity : double.PositiveInfinity;
            double[] bestX = null;
            int nodes = 0;

            var stack = new Stack<BranchNode>();
            stack.Push(new BranchNode(matrix, signs));

            while (stack.Count > 0)
            {
                if (++nodes > MaxNodes)
                    return new SimplexResult
                    {
                        Success = false,
                        Message = "Превышен лимит ветвлений (задача слишком велика для точного целочисленного решения)."
                    };

                var node = stack.Pop();
                var lp = Solve(objective, node.Matrix, node.Signs, isMax);
                if (!lp.Success)
                    continue; // узел недопустим — отсекаем

                double value = lp.MaxValue;

                // Отсечение: узел не может улучшить текущий рекорд.
                if (isMax ? value <= bestValue + IntEpsilon : value >= bestValue - IntEpsilon)
                    continue;

                int fracVar = FindFractional(lp.X);
                if (fracVar < 0)
                {
                    // Решение целочисленное — кандидат в рекорд.
                    bestValue = value;
                    bestX = lp.X.Select(x => Math.Round(x)).ToArray();
                    continue;
                }

                double lower = Math.Floor(lp.X[fracVar]);
                stack.Push(node.WithConstraint(fracVar, "≤", lower, vars));
                stack.Push(node.WithConstraint(fracVar, "≥", lower + 1, vars));
            }

            if (bestX == null)
                return new SimplexResult
                {
                    Success = false,
                    Message = "Целочисленного решения не существует (нет допустимых целых точек)."
                };

            return new SimplexResult { Success = true, X = bestX, MaxValue = bestValue };
        }

        private static int FindFractional(double[] x)
        {
            for (int i = 0; i < x.Length; i++)
                if (Math.Abs(x[i] - Math.Round(x[i])) > IntEpsilon)
                    return i;
            return -1;
        }

        private sealed class BranchNode
        {
            public double[,] Matrix { get; }
            public string[] Signs { get; }

            public BranchNode(double[,] matrix, string[] signs)
            {
                Matrix = matrix;
                Signs = signs;
            }

            public BranchNode WithConstraint(int varIndex, string sign, double rhs, int vars)
            {
                int rows = Matrix.GetLength(0);
                var matrix = new double[rows + 1, vars + 1];
                Array.Copy(Matrix, matrix, Matrix.Length);
                matrix[rows, varIndex] = 1;
                matrix[rows, vars] = rhs;

                var signs = new string[rows + 1];
                Array.Copy(Signs, signs, rows);
                signs[rows] = sign;

                return new BranchNode(matrix, signs);
            }
        }
    }
}