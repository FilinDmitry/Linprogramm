using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Mattan
{
    internal class SimplexResult
    {
        public bool Success { get; set; }
        public double[] X { get; set; }
        public double MaxValue { get; set; }
        public string Message { get; set; }
    }
}
