using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;


namespace Mattan.Models
{
    
    public class LinearProblem
    {
        public double[] Objective { get; set; }
        public bool IsMax { get; set; }
        public double[,] ConstraintMatrix { get; set; }
        public string[] Signs { get; set; }
        public double[] RightHandSides { get; set; }

        public int VariableCount => Objective?.Length ?? 0;
        public int ConstraintCount => Signs?.Length ?? 0;
    }
}
