"use client";

import { ResponsiveContainer, LineChart, CartesianGrid, XAxis, YAxis, Tooltip, Line } from "recharts";
import clsx from "clsx";

const data = [
  { name: "Mon", current: 1200, prev: 900 },
  { name: "Tue", current: 1600, prev: 1100 },
  { name: "Wed", current: 900, prev: 1000 },
  { name: "Thu", current: 1800, prev: 1400 },
  { name: "Fri", current: 2100, prev: 1700 },
  { name: "Sat", current: 1700, prev: 1300 },
  { name: "Sun", current: 2400, prev: 1900 },
  { name: "Mon", current: 2000, prev: 1600 },
  { name: "Tue", current: 2300, prev: 1800 },
  { name: "Wed", current: 2500, prev: 1900 },
  { name: "Thu", current: 2800, prev: 2100 },
  { name: "Fri", current: 3200, prev: 2300 },
];

export function LineChartCard({ className }: { className?: string }) {
  return (
    <div className={clsx("rounded-xl border border-border bg-card p-4", className)}>
      <div className="mb-3 flex items-center justify-between">
        <h3 className="text-sm font-medium text-foreground/80">Revenue</h3>
        <div className="text-xs text-foreground/60">Last 12 days</div>
      </div>
      <div className="h-64 w-full">
        <ResponsiveContainer width="100%" height="100%">
          <LineChart data={data} margin={{ top: 10, right: 16, left: 0, bottom: 0 }}>
            <CartesianGrid stroke="rgba(255,255,255,.08)" vertical={false} />
            <XAxis dataKey="name" tickLine={false} axisLine={false} stroke="rgba(255,255,255,.5)" tickMargin={8} />
            <YAxis tickLine={false} axisLine={false} stroke="rgba(255,255,255,.5)" tickMargin={8} />
            <Tooltip
              contentStyle={{ background: "#0f1012", border: "1px solid #26272b", borderRadius: 12 }}
              labelStyle={{ color: "#9ca3af" }}
              itemStyle={{ color: "#e5e7eb" }}
            />
            <Line type="monotone" dataKey="prev" stroke="#64748b" strokeWidth={2} dot={false} />
            <Line type="monotone" dataKey="current" stroke="#22c55e" strokeWidth={2} dot={false} />
          </LineChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
}
