using Mattan.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Mattan.Core
{

    public static class SolverMatrix
    {
        public static double[,] WithRhs(LinearProblem problem)
        {
            int cons = problem.ConstraintCount;
            int vars = problem.VariableCount;
            var matrix = new double[cons, vars + 1];

            for (int i = 0; i < cons; i++)
            {
                for (int j = 0; j < vars; j++)
                    matrix[i, j] = problem.ConstraintMatrix[i, j];
                matrix[i, vars] = problem.RightHandSides[i];
            }
            return matrix;
        }
    }
}
