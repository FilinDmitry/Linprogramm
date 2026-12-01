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
    }
}