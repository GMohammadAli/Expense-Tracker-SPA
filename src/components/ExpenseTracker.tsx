import React, { useState } from "react";
import * as XLSX from "xlsx";
import { Upload, Plus, Trash2, DollarSign } from "lucide-react";

interface Transaction {
  id: string;
  txnDate: string;
  valueDate: string;
  description: string;
  refNo: string;
  debit: number;
  credit: number;
  balance: number;
  amount: number;
  category: string;
}

interface Category {
  id: string;
  name: string;
}

interface CategorySummary {
  category: string;
  expenses: number;
  profit: number;
  total: number;
}

export default function ExpenseTracker() {
  const [transactions, setTransactions] = useState<Transaction[]>([]);
  const [categories, setCategories] = useState<Category[]>([
    { id: "1", name: "Uncategorized" },
    { id: "2", name: "Personal Expenses" },
    { id: "3", name: "Family Expenses" },
    { id: "4", name: "Axis Bank Return Amount" },
  ]);
  const [newCategoryName, setNewCategoryName] = useState("");
  const [loading, setLoading] = useState(true);

  // Load data on mount
  React.useEffect(() => {
    loadData();
  }, []);

  const loadData = async () => {
    try {
      // Load transactions
      const txnResult = await localStorage.get("expense-transactions");
      if (txnResult?.value) {
        setTransactions(JSON.parse(txnResult.value));
      }

      // Load categories
      const catResult = await localStorage.get("expense-categories");
      if (catResult?.value) {
        setCategories(JSON.parse(catResult.value));
      }
    } catch (error) {
      console.log("No saved data found, starting fresh", error);
    } finally {
      setLoading(false);
    }
  };

  const saveTransactions = async (txns: Transaction[]) => {
    try {
      await localStorage.set("expense-transactions", JSON.stringify(txns));
      setTransactions(txns);
    } catch (error) {
      console.error("Failed to save transactions:", error);
      setTransactions(txns);
    }
  };

  const saveCategories = async (cats: Category[]) => {
    try {
      await localStorage.set("expense-categories", JSON.stringify(cats));
      setCategories(cats);
    } catch (error) {
      console.error("Failed to save categories:", error);
      setCategories(cats);
    }
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      const data = event.target?.result;
      const workbook = XLSX.read(data, { type: "binary" });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet);

      const parsedTransactions: Transaction[] = jsonData.map(
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        (row: any, index) => {
          const debit = parseFloat(row.Debit || row.debit || 0);
          const credit = parseFloat(row.Credit || row.credit || 0);
          const amount = credit > 0 ? credit : debit > 0 ? -debit : 0;

          // Helper function to format date
          const formatDate = (dateValue: Date) => {
            if (!dateValue) return "";

            // If it's already a string, return it
            if (typeof dateValue === "string") return dateValue;

            // If it's an Excel serial date number
            if (typeof dateValue === "number") {
              const date = new Date((dateValue - 25569) * 86400 * 1000);
              const day = String(date.getDate()).padStart(2, "0");
              const month = String(date.getMonth() + 1).padStart(2, "0");
              const year = date.getFullYear();
              return `${day}/${month}/${year}`;
            }

            return String(dateValue);
          };

          return {
            id: `txn-${Date.now()}-${index}`,
            txnDate: formatDate(
              row["Txn Date"] || row["txn date"] || row.TxnDate
            ),
            valueDate: formatDate(
              row["Value Date"] || row["value date"] || row.ValueDate
            ),
            description: row.Description || row.description || "",
            refNo:
              row["Ref No./Cheque No."] ||
              row["ref no./cheque no."] ||
              row.RefNo ||
              "",
            debit: debit,
            credit: credit,
            balance: parseFloat(row.Balance || row.balance || 0),
            amount: amount,
            category: "Uncategorized",
          };
        }
      );

      setTransactions(parsedTransactions);
      saveTransactions(parsedTransactions);
    };
    reader.readAsBinaryString(file);
  };

  const addCategory = () => {
    if (!newCategoryName.trim()) return;
    const newCategory: Category = {
      id: `cat-${Date.now()}`,
      name: newCategoryName.trim(),
    };
    const updatedCategories = [...categories, newCategory];
    saveCategories(updatedCategories);
    setNewCategoryName("");
  };

  const deleteCategory = (categoryId: string) => {
    const categoryToDelete = categories.find((c) => c.id === categoryId);
    if (!categoryToDelete) return;

    const updatedCategories = categories.filter((c) => c.id !== categoryId);
    const updatedTransactions = transactions.map((t) =>
      t.category === categoryToDelete.name
        ? { ...t, category: "Uncategorized" }
        : t
    );

    saveCategories(updatedCategories);
    saveTransactions(updatedTransactions);
  };

  const updateTransactionCategory = (
    transactionId: string,
    category: string
  ) => {
    const updatedTransactions = transactions.map((t) =>
      t.id === transactionId ? { ...t, category } : t
    );
    saveTransactions(updatedTransactions);
  };

  const getCategorySummary = (): CategorySummary[] => {
    const summary: { [key: string]: CategorySummary } = {};

    transactions.forEach((t) => {
      if (!summary[t.category]) {
        summary[t.category] = {
          category: t.category,
          expenses: 0,
          profit: 0,
          total: 0,
        };
      }

      if (t.amount < 0) {
        summary[t.category].expenses += Math.abs(t.amount);
      } else {
        summary[t.category].profit += t.amount;
      }
      summary[t.category].total += t.amount;
    });

    return Object.values(summary);
  };

  const categorySummary = getCategorySummary();
  const totalExpenses = categorySummary.reduce((sum, c) => sum + c.expenses, 0);
  const totalProfit = categorySummary.reduce((sum, c) => sum + c.profit, 0);
  const netTotal = totalProfit - totalExpenses;

  const clearAllData = async () => {
    if (
      confirm("Are you sure you want to clear all data? This cannot be undone.")
    ) {
      try {
        await localStorage.delete("expense-transactions");
        await localStorage.delete("expense-categories");
        setTransactions([]);
        setCategories([{ id: "1", name: "Uncategorized" }]);
      } catch (error) {
        console.error("Failed to clear data:", error);
      }
    }
  };

  if (loading) {
    return (
      <div className="min-h-screen bg-linear-to-br from-blue-50 to-indigo-100 flex items-center justify-center">
        <div className="text-center">
          <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-indigo-600 mx-auto mb-4"></div>
          <p className="text-gray-600">Loading your data...</p>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-linear-to-br from-blue-50 to-indigo-100 p-6">
      <div className="max-w-7xl mx-auto">
        <h1 className="text-4xl font-bold text-gray-800 mb-8 flex items-center gap-3 justify-between">
          <div className="flex items-center gap-3">
            <DollarSign className="text-indigo-600" size={40} />
            Expense Tracker
          </div>
          <button
            onClick={clearAllData}
            className="text-sm bg-red-500 text-white px-4 py-2 rounded-lg hover:bg-red-600 flex items-center gap-2"
          >
            <Trash2 size={16} /> Clear All Data
          </button>
        </h1>

        {/* Category Management */}
        <div className="bg-white rounded-lg shadow-md p-6 mb-6">
          <h2 className="text-xl font-semibold mb-4 text-gray-700">
            Manage Categories
          </h2>
          <div className="flex gap-2 mb-4">
            <input
              type="text"
              value={newCategoryName}
              onChange={(e) => setNewCategoryName(e.target.value)}
              onKeyPress={(e) => e.key === "Enter" && addCategory()}
              placeholder="New category name"
              className="flex-1 px-4 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-500"
            />
            <button
              onClick={addCategory}
              className="bg-indigo-600 text-white px-4 py-2 rounded-lg hover:bg-indigo-700 flex items-center gap-2"
            >
              <Plus size={20} /> Add
            </button>
          </div>
          <div className="flex flex-wrap gap-2">
            {categories.map((cat) => (
              <div
                key={cat.id}
                className="bg-indigo-100 px-3 py-1 rounded-full flex items-center gap-2"
              >
                <span className="text-sm font-medium text-indigo-800">
                  {cat.name}
                </span>
                {cat.name !== "Uncategorized" && (
                  <button
                    title="delete-button"
                    onClick={() => deleteCategory(cat.id)}
                    className="text-red-600 hover:text-red-800"
                  >
                    <Trash2 size={14} />
                  </button>
                )}
              </div>
            ))}
          </div>
        </div>

        {/* File Upload */}
        <div className="bg-white rounded-lg shadow-md p-6 mb-6">
          <h2 className="text-xl font-semibold mb-4 text-gray-700">
            Upload Transactions
          </h2>
          <label className="flex items-center justify-center w-full h-32 border-2 border-dashed border-gray-300 rounded-lg cursor-pointer hover:border-indigo-500 hover:bg-indigo-50 transition">
            <div className="flex flex-col items-center">
              <Upload className="text-gray-400 mb-2" size={32} />
              <span className="text-sm text-gray-600">
                Click to upload Excel file
              </span>
            </div>
            <input
              type="file"
              accept=".xlsx,.xls"
              onChange={handleFileUpload}
              className="hidden"
            />
          </label>
        </div>

        {/* Summary */}
        {transactions.length > 0 && (
          <div className="bg-white rounded-lg shadow-md p-6 mb-6">
            <h2 className="text-xl font-semibold mb-4 text-gray-700">
              Summary by Category
            </h2>
            <div className="overflow-x-auto">
              <table className="w-full">
                <thead>
                  <tr className="border-b-2 border-gray-200">
                    <th className="text-left py-3 px-4 font-semibold text-gray-700">
                      Category
                    </th>
                    <th className="text-right py-3 px-4 font-semibold text-gray-700">
                      Expenses (₹)
                    </th>
                    <th className="text-right py-3 px-4 font-semibold text-gray-700">
                      Profit (₹)
                    </th>
                    <th className="text-right py-3 px-4 font-semibold text-gray-700">
                      Net (₹)
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {categorySummary.map((summary) => (
                    <tr
                      key={summary.category}
                      className="border-b border-gray-100 hover:bg-gray-50"
                    >
                      <td className="py-3 px-4 font-medium">
                        {summary.category}
                      </td>
                      <td className="py-3 px-4 text-right text-red-600">
                        ₹{summary.expenses.toFixed(2)}
                      </td>
                      <td className="py-3 px-4 text-right text-green-600">
                        ₹{summary.profit.toFixed(2)}
                      </td>
                      <td className="py-3 px-4 text-right font-semibold">
                        ₹{summary.total.toFixed(2)}
                      </td>
                    </tr>
                  ))}
                  <tr className="bg-indigo-50 font-bold">
                    <td className="py-3 px-4">TOTAL</td>
                    <td className="py-3 px-4 text-right text-red-600">
                      ₹{totalExpenses.toFixed(2)}
                    </td>
                    <td className="py-3 px-4 text-right text-green-600">
                      ₹{totalProfit.toFixed(2)}
                    </td>
                    <td
                      className={`py-3 px-4 text-right ${
                        netTotal >= 0 ? "text-green-600" : "text-red-600"
                      }`}
                    >
                      ₹{netTotal.toFixed(2)}
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Transactions Table */}
        {transactions.length > 0 && (
          <div className="bg-white rounded-lg shadow-md p-6">
            <h2 className="text-xl font-semibold mb-4 text-gray-700">
              Transactions ({transactions.length})
            </h2>
            <div className="overflow-x-auto">
              <table className="w-full">
                <thead>
                  <tr className="border-b-2 border-gray-200">
                    <th className="text-left py-3 px-4 font-semibold text-gray-700">
                      Txn Date
                    </th>
                    <th className="text-left py-3 px-4 font-semibold text-gray-700">
                      Value Date
                    </th>
                    <th className="text-left py-3 px-4 font-semibold text-gray-700">
                      Description
                    </th>
                    <th className="text-left py-3 px-4 font-semibold text-gray-700">
                      Ref No.
                    </th>
                    <th className="text-right py-3 px-4 font-semibold text-gray-700">
                      Debit (₹)
                    </th>
                    <th className="text-right py-3 px-4 font-semibold text-gray-700">
                      Credit (₹)
                    </th>
                    <th className="text-right py-3 px-4 font-semibold text-gray-700">
                      Balance (₹)
                    </th>
                    <th className="text-left py-3 px-4 font-semibold text-gray-700">
                      Category
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {transactions.map((txn) => (
                    <tr
                      key={txn.id}
                      className="border-b border-gray-100 hover:bg-gray-50"
                    >
                      <td className="py-3 px-4 text-sm whitespace-nowrap">
                        {txn.txnDate}
                      </td>
                      <td className="py-3 px-4 text-sm text-gray-600 whitespace-nowrap">
                        {txn.valueDate}
                      </td>
                      <td className="py-3 px-4 min-w-[200px]">
                        {txn.description}
                      </td>
                      <td className="py-3 px-4 text-sm text-gray-600">
                        {txn.refNo}
                      </td>
                      <td className="py-3 px-4 text-right font-semibold text-red-600 whitespace-nowrap">
                        {txn.debit > 0 ? `₹${txn.debit.toFixed(2)}` : "-"}
                      </td>
                      <td className="py-3 px-4 text-right font-semibold text-green-600 whitespace-nowrap">
                        {txn.credit > 0 ? `₹${txn.credit.toFixed(2)}` : "-"}
                      </td>
                      <td className="py-3 px-4 text-right text-gray-700 whitespace-nowrap">
                        ₹{txn.balance.toFixed(2)}
                      </td>
                      <td className="py-3 px-4 min-w-[180px]">
                        <select
                          title="cat-selector"
                          value={txn.category}
                          onChange={(e) =>
                            updateTransactionCategory(txn.id, e.target.value)
                          }
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-500 text-sm bg-white"
                        >
                          {categories.map((cat) => (
                            <option key={cat.id} value={cat.name}>
                              {cat.name}
                            </option>
                          ))}
                        </select>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {transactions.length === 0 && (
          <div className="bg-white rounded-lg shadow-md p-12 text-center">
            <Upload className="mx-auto text-gray-300 mb-4" size={64} />
            <p className="text-gray-500 text-lg">
              Upload an Excel file to get started
            </p>
            <p className="text-gray-400 text-sm mt-2">
              Your Excel should have columns: Txn Date, Description, Debit,
              Credit, Balance
            </p>
          </div>
        )}
      </div>
    </div>
  );
}
