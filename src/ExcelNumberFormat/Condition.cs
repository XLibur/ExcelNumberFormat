namespace ExcelNumberFormat
{
    internal class Condition
    {
        public string Operator { get; set; }
        public double Value { get; set; }

        /// <summary>
        /// Whether only a negative number can meet the condition.
        /// </summary>
        public bool OnlyNegativesMeet => Operator switch
        {
            "<" => Value <= 0,
            "<=" or "=" => Value < 0,
            _ => false,
        };

        public bool Evaluate(double lhs)
        {
            switch (Operator)
            {
                case "<":
                    return lhs < Value;
                case "<=":
                    return lhs <= Value;
                case ">":
                    return lhs > Value;
                case ">=":
                    return lhs >= Value;
                case "<>":
                    return lhs != Value;
                case "=":
                    return lhs == Value;
            }

            return false;
        }
    }
}
