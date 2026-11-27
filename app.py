
import React, { useMemo, useState } from "react";
import { motion } from "framer-motion";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { Badge } from "@/components/ui/badge";
import { Calculator, CheckCircle2, Download, FileSpreadsheet, Plus, Search, Trash2, Users } from "lucide-react";

const employees = {
  "100101": { name: "Ananya Rao", email: "ananya.rao@example.com", manager: "Vikram Shah", product: "Payments" },
  "100102": { name: "Karthik Iyer", email: "karthik.iyer@example.com", manager: "Meera Nair", product: "Digital Banking" },
  "100103": { name: "Priya Menon", email: "priya.menon@example.com", manager: "Vikram Shah", product: "Payments" },
};

const initial = {
  associateId: "",
  associateName: "",
  email: "",
  managerName: "",
  product: "",
  officeTiming: "",
  shift: "",
  fromDate: "",
  toDate: "",
  workingDays: "",
  comments: "",
  finalAllowanceDays: "",
  allowancePerDay: "",
};

const shifts = [
  { name: "General Shift", rate: 0 },
  { name: "Second Shift", rate: 250 },
  { name: "Night Shift", rate: 500 },
];

export default function ShiftAllowancePrototype() {
  const [form, setForm] = useState(initial);
  const [entries, setEntries] = useState([]);
  const [message, setMessage] = useState("");

  const total = useMemo(() => {
    return (Number(form.finalAllowanceDays) || 0) * (Number(form.allowancePerDay) || 0);
  }, [form.finalAllowanceDays, form.allowancePerDay]);

  const update = (key, value) => setForm((p) => ({ ...p, [key]: value }));

  const lookupEmployee = () => {
    const employee = employees[form.associateId.trim()];
    if (!employee) {
      setMessage("Associate ID not found in the employee master.");
      setForm((p) => ({ ...p, associateName: "", email: "", managerName: "", product: "" }));
      return;
    }
    setForm((p) => ({
      ...p,
      associateName: employee.name,
      email: employee.email,
      managerName: employee.manager,
      product: employee.product,
    }));
    setMessage("Employee details loaded from the master data.");
  };

  const chooseShift = (value) => {
    const selected = shifts.find((s) => s.name === value);
    setForm((p) => ({ ...p, shift: value, allowancePerDay: String(selected?.rate ?? "") }));
  };

  const saveEntry = () => {
    if (!form.associateId || !form.associateName || !form.fromDate || !form.toDate || !form.finalAllowanceDays) {
      setMessage("Complete Associate ID, date range, and allowance days before saving.");
      return;
    }
    const row = {
      ...form,
      id: Date.now(),
      totalAllowance: total,
    };
    setEntries((p) => [row, ...p]);
    setForm(initial);
    setMessage("Allowance entry saved in the demo table.");
  };

  const exportCsv = () => {
    const headers = [
      "Associate ID", "Associate Name", "Email", "Manager Name", "Product", "Office Timing",
      "Shift", "From Date", "To Date", "Working Days", "Comments", "Final Allowance Days",
      "Shift Allowance INR Per Day", "Total Shift Allowance INR"
    ];
    const rows = entries.map((e) => [
      e.associateId, e.associateName, e.email, e.managerName, e.product, e.officeTiming,
      e.shift, e.fromDate, e.toDate, e.workingDays, e.comments, e.finalAllowanceDays,
      e.allowancePerDay, e.totalAllowance
    ]);
    const escape = (v) => `"${String(v ?? "").replaceAll('"', '""')}"`;
    const csv = [headers, ...rows].map((r) => r.map(escape).join(",")).join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "shift_allowance_entries.csv";
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <header className="bg-gradient-to-r from-indigo-950 via-indigo-900 to-blue-800 text-white">
        <div className="mx-auto max-w-7xl px-6 py-8">
          <div className="flex flex-col gap-5 md:flex-row md:items-center md:justify-between">
            <div>
              <div className="mb-2 flex items-center gap-2 text-blue-200">
                <FileSpreadsheet className="h-5 w-5" />
                <span className="text-sm font-medium tracking-wide">ALLOWANCE OPERATIONS</span>
              </div>
              <h1 className="text-3xl font-semibold tracking-tight">Shift Allowance Entry</h1>
              <p className="mt-2 max-w-2xl text-sm text-blue-100">Search an employee, enter the applicable period, and calculate the payable allowance before writing it to Excel.</p>
            </div>
            <div className="flex gap-3">
              <div className="rounded-2xl bg-white/10 px-4 py-3 backdrop-blur">
                <div className="text-xs text-blue-200">Demo records</div>
                <div className="text-2xl font-semibold">{entries.length}</div>
              </div>
              <div className="rounded-2xl bg-white/10 px-4 py-3 backdrop-blur">
                <div className="text-xs text-blue-200">Total value</div>
                <div className="text-2xl font-semibold">₹{entries.reduce((s, e) => s + e.totalAllowance, 0).toLocaleString("en-IN")}</div>
              </div>
            </div>
          </div>
        </div>
      </header>

      <main className="mx-auto grid max-w-7xl gap-6 px-6 py-7 lg:grid-cols-[1fr_340px]">
        <motion.div initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }}>
          <Card className="rounded-2xl border-0 shadow-sm">
            <CardHeader className="border-b border-slate-100">
              <CardTitle className="flex items-center gap-2 text-lg"><Users className="h-5 w-5 text-indigo-700" />Employee and allowance details</CardTitle>
            </CardHeader>
            <CardContent className="p-6">
              <div className="mb-6 rounded-2xl border border-indigo-100 bg-indigo-50 p-4">
                <Label htmlFor="associateId">Associate ID</Label>
                <div className="mt-2 flex gap-2">
                  <Input id="associateId" value={form.associateId} onChange={(e) => update("associateId", e.target.value)} onKeyDown={(e) => e.key === "Enter" && lookupEmployee()} placeholder="Try 100101, 100102, or 100103" />
                  <Button onClick={lookupEmployee} className="bg-indigo-700 hover:bg-indigo-800"><Search className="mr-2 h-4 w-4" />Find</Button>
                </div>
                {message && <p className="mt-2 text-sm text-slate-600">{message}</p>}
              </div>

              <div className="grid gap-5 md:grid-cols-2">
                {[
                  ["Associate Name", "associateName"], ["Email", "email"], ["Manager Name", "managerName"], ["Product", "product"]
                ].map(([label, key]) => (
                  <div key={key}><Label>{label}</Label><Input className="mt-2 bg-slate-50" value={form[key]} readOnly /></div>
                ))}
                <div><Label>Office Timing</Label><Input className="mt-2" value={form.officeTiming} onChange={(e) => update("officeTiming", e.target.value)} placeholder="Example: 2:00 PM - 11:00 PM" /></div>
                <div>
                  <Label>Shift (as per Infinite)</Label>
                  <Select value={form.shift} onValueChange={chooseShift}>
                    <SelectTrigger className="mt-2"><SelectValue placeholder="Select shift" /></SelectTrigger>
                    <SelectContent>{shifts.map((s) => <SelectItem key={s.name} value={s.name}>{s.name}</SelectItem>)}</SelectContent>
                  </Select>
                </div>
                <div><Label>From Date</Label><Input className="mt-2" type="date" value={form.fromDate} onChange={(e) => update("fromDate", e.target.value)} /></div>
                <div><Label>To Date</Label><Input className="mt-2" type="date" value={form.toDate} onChange={(e) => update("toDate", e.target.value)} /></div>
                <div><Label>Working Days</Label><Input className="mt-2" type="number" min="0" value={form.workingDays} onChange={(e) => update("workingDays", e.target.value)} placeholder="22" /></div>
                <div><Label>Final Allowance Days</Label><Input className="mt-2" type="number" min="0" value={form.finalAllowanceDays} onChange={(e) => update("finalAllowanceDays", e.target.value)} placeholder="20" /></div>
                <div><Label>Shift Allowance (INR) / Day</Label><Input className="mt-2" type="number" min="0" value={form.allowancePerDay} onChange={(e) => update("allowancePerDay", e.target.value)} placeholder="500" /></div>
                <div className="rounded-2xl bg-emerald-50 p-4"><Label>Total Shift Allowance (INR)</Label><div className="mt-1 text-3xl font-semibold text-emerald-700">₹{total.toLocaleString("en-IN")}</div></div>
                <div className="md:col-span-2"><Label>Comments</Label><Textarea className="mt-2" value={form.comments} onChange={(e) => update("comments", e.target.value)} placeholder="Add exception, leave, holiday, or approval notes" /></div>
              </div>

              <div className="mt-6 flex flex-wrap justify-end gap-3">
                <Button variant="outline" onClick={() => { setForm(initial); setMessage(""); }}>Clear</Button>
                <Button onClick={saveEntry} className="bg-indigo-700 hover:bg-indigo-800"><Plus className="mr-2 h-4 w-4" />Add allowance entry</Button>
              </div>
            </CardContent>
          </Card>
        </motion.div>

        <div className="space-y-6">
          <Card className="rounded-2xl border-0 shadow-sm">
            <CardHeader><CardTitle className="flex items-center gap-2 text-lg"><Calculator className="h-5 w-5 text-emerald-700" />Calculation</CardTitle></CardHeader>
            <CardContent>
              <div className="rounded-2xl bg-slate-900 p-5 text-white">
                <div className="text-sm text-slate-300">Allowance days × Daily rate</div>
                <div className="mt-2 text-xl">{Number(form.finalAllowanceDays) || 0} × ₹{(Number(form.allowancePerDay) || 0).toLocaleString("en-IN")}</div>
                <div className="mt-4 border-t border-slate-700 pt-4 text-3xl font-semibold">₹{total.toLocaleString("en-IN")}</div>
              </div>
              <div className="mt-4 space-y-3 text-sm text-slate-600">
                <div className="flex gap-2"><CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" />Employee master lookup prevents repeated typing.</div>
                <div className="flex gap-2"><CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" />Read-only employee fields reduce accidental changes.</div>
                <div className="flex gap-2"><CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" />Amount is calculated automatically.</div>
              </div>
            </CardContent>
          </Card>
        </div>
      </main>

      <section className="mx-auto max-w-7xl px-6 pb-10">
        <Card className="overflow-hidden rounded-2xl border-0 shadow-sm">
          <CardHeader className="flex flex-row items-center justify-between border-b border-slate-100">
            <div><CardTitle className="text-lg">Saved entries</CardTitle><p className="mt-1 text-sm text-slate-500">In production, these rows are written to AllowanceEntries.xlsx.</p></div>
            <Button variant="outline" onClick={exportCsv} disabled={!entries.length}><Download className="mr-2 h-4 w-4" />Export CSV</Button>
          </CardHeader>
          <CardContent className="p-0">
            {entries.length === 0 ? (
              <div className="p-10 text-center text-sm text-slate-500">No entries yet. Add the first allowance record above.</div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full min-w-[900px] text-left text-sm">
                  <thead className="bg-slate-50 text-xs uppercase tracking-wide text-slate-500"><tr>{["Associate", "Product", "Shift", "Period", "Days", "Rate", "Total", ""].map((h) => <th key={h} className="px-5 py-3">{h}</th>)}</tr></thead>
                  <tbody className="divide-y divide-slate-100">
                    {entries.map((e) => (
                      <tr key={e.id} className="hover:bg-slate-50">
                        <td className="px-5 py-4"><div className="font-medium">{e.associateName}</div><div className="text-xs text-slate-500">{e.associateId}</div></td>
                        <td className="px-5 py-4">{e.product}</td>
                        <td className="px-5 py-4"><Badge variant="secondary">{e.shift}</Badge></td>
                        <td className="px-5 py-4">{e.fromDate} to {e.toDate}</td>
                        <td className="px-5 py-4">{e.finalAllowanceDays}</td>
                        <td className="px-5 py-4">₹{Number(e.allowancePerDay).toLocaleString("en-IN")}</td>
                        <td className="px-5 py-4 font-semibold text-emerald-700">₹{e.totalAllowance.toLocaleString("en-IN")}</td>
                        <td className="px-5 py-4"><Button variant="ghost" size="icon" onClick={() => setEntries((p) => p.filter((x) => x.id !== e.id))}><Trash2 className="h-4 w-4 text-rose-600" /></Button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </CardContent>
        </Card>
      </section>
    </div>
  );
}
