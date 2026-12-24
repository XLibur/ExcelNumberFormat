namespace ExcelNumberFormat
{
    internal class Condition
    {
        public string Operator { get; set; }
        public double Value { get; set; }

        /// <summary>
        /// Whether a number that meets the condition shows without its minus sign. That is so if only a negative number can meet it.
        /// It is also so for "=" with an operand above 0, which a negative number meets only when it is far from the operand.
        /// </summary>
        public bool HidesSignWhenMet => Operator switch
        {
            "<" => Value <= 0,
            "<=" => Value < 0,
            "=" => Value != 0,
            _ => false,
        };

        /// <summary>
        /// Whether a number meets the condition. Excel subtracts the operand from the number and looks at the sign.
        /// A difference that is too large for a double counts as no difference, so -1E+308 is equal to 9E+307.
        /// </summary>
        public bool Evaluate(double lhs)
        {
            var isEqual = lhs == Value || (double.IsFinite(lhs) && double.IsInfinity(lhs - Value));
            switch (Operator)
            {
                case "<":
                    return !isEqual && lhs < Value;
                case "<=":
                    return isEqual || lhs < Value;
                case ">":
                    return !isEqual && lhs > Value;
                case ">=":
                    return isEqual || lhs > Value;
                case "<>":
                    return !isEqual;
                case "=":
                    return isEqual;
            }

            return false;
        }
    }
}
