import type { TransactionRecord } from "./types";

const defaults = {
  income: ["Salario", "Freelance", "Inversión", "Alquiler cobrado", "Bono", "Otro ingreso"],
  expense: ["Supermercado", "Comida", "Transporte", "Servicios", "Salud", "Educación",
    "Entretenimiento", "Ropa", "Hogar", "Tarjetas", "Deudas", "Otro gasto"]
};

export function catalogKey(value: string) {
  return value.trim().normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase();
}

export function transactionCategories(transactions: TransactionRecord[]) {
  const income = new Map(defaults.income.map(name => [catalogKey(name), name]));
  const expense = new Map(defaults.expense.map(name => [catalogKey(name), name]));
  for (const item of transactions) {
    const label = item.category.trim();
    const key = catalogKey(label);
    const catalog = item.type === "income" ? income : expense;
    if (key && !catalog.has(key)) catalog.set(key, label);
  }
  return { income: [...income.values()], expense: [...expense.values()] };
}
