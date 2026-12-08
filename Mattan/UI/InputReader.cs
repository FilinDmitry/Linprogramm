using System.Globalization;
using Mattan.Models;

namespace Mattan.UI
{
    public static class InputReader
    {
        public static LinearProblem Read(ProblemInputSurface input, int vars, int cons)
        {
            var problem = new LinearProblem
            {
                Objective = new double[vars],
                IsMax = input.IsMax,
                Signs = new string[cons],
                RightHandSides = new double[cons],
                ConstraintMatrix = new double[cons, vars]
            };

            for (int j = 0; j < vars; j++)
                problem.Objective[j] = Parse(input.GetObjectiveText(j));

            for (int i = 0; i < cons; i++)
            {
                for (int j = 0; j < vars; j++)
                    problem.ConstraintMatrix[i, j] = Parse(input.GetConstraintText(i, j));
                problem.Signs[i] = input.GetSign(i) ?? "≤";
                problem.RightHandSides[i] = Parse(input.GetRhsText(i));
            }
            return problem;
        }

        private static double Parse(string text)
        {
            text = (text ?? "").Trim().Replace(',', '.');
            return double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double value)
                ? value : 0;
        }
    }
}