using System;

namespace Parser.Core.Models
{
    public class Payment
    {
        public DateTime? OperationDate { get; set; }
        public DateTime? DocumentDate { get; set; }
        public string DocumentNumber { get; set; }

        public decimal? Debit { get; set; }
        public decimal? Credit { get; set; }
        public string Currency { get; set; }

        public Counterparty Payer { get; set; } = new Counterparty();
        public Counterparty Recipient { get; set; } = new Counterparty();

        public string Purpose { get; set; }
        public string PurposeCode { get; set; }
    }

    public class Counterparty
    {
        public string Name { get; set; }
        public string Bin { get; set; }
        public string Iik { get; set; }
        public string Bik { get; set; }
        public string BankName { get; set; }

        public string ToDisplayString()
        {
            var parts = new System.Collections.Generic.List<string>();
            if (!string.IsNullOrWhiteSpace(Name)) parts.Add(Name);
            if (!string.IsNullOrWhiteSpace(Bin)) parts.Add("БИН: " + Bin);
            if (!string.IsNullOrWhiteSpace(Iik)) parts.Add("ИИК: " + Iik);
            if (!string.IsNullOrWhiteSpace(Bik)) parts.Add("БИК: " + Bik);
            if (!string.IsNullOrWhiteSpace(BankName)) parts.Add(BankName);
            return string.Join(Environment.NewLine, parts);
        }
    }
}
