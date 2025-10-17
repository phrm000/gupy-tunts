"use client";

import { ResponsiveContainer, BarChart, CartesianGrid, XAxis, YAxis, Tooltip, Bar } from "recharts";
import clsx from "clsx";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";

const data = [
  { name: "Jan", value: 1200 },
  { name: "Feb", value: 900 },
  { name: "Mar", value: 1600 },
  { name: "Apr", value: 1400 },
  { name: "May", value: 2000 },
  { name: "Jun", value: 1800 },
];

export function BarChartCard({ className }: { className?: string }) {
  return (
    <Card className={clsx(className)}>
      <CardHeader className="mb-0 pb-0">
        <div className="mb-3 flex items-center justify-between">
          <CardTitle className="text-sm font-medium text-muted-foreground">Monthly Sales</CardTitle>
          <div className="text-xs text-muted-foreground">Last 6 months</div>
        </div>
      </CardHeader>
      <CardContent>
        <div className="h-64 w-full">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={data} margin={{ top: 10, right: 16, left: 0, bottom: 0 }}>
              <CartesianGrid stroke="rgba(255,255,255,.08)" vertical={false} />
              <XAxis dataKey="name" tickLine={false} axisLine={false} stroke="rgba(255,255,255,.5)" tickMargin={8} />
              <YAxis tickLine={false} axisLine={false} stroke="rgba(255,255,255,.5)" tickMargin={8} />
              <Tooltip
                contentStyle={{ background: "#0f1012", border: "1px solid #26272b", borderRadius: 12 }}
                labelStyle={{ color: "#9ca3af" }}
                itemStyle={{ color: "#e5e7eb" }}
              />
              <Bar dataKey="value" fill="#22c55e" radius={[6, 6, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </CardContent>
    </Card>
  );
}
