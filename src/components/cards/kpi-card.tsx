import { ReactNode } from "react";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";

export function KpiCard({
  title,
  value,
  delta,
  icon,
}: {
  title: string;
  value: string;
  delta?: string;
  icon?: ReactNode;
}) {
  return (
    <Card className="p-0">
      <CardHeader className="flex flex-row items-center justify-between space-y-0 pb-2">
        <CardTitle className="text-sm font-medium text-muted-foreground">{title}</CardTitle>
        {icon}
      </CardHeader>
      <CardContent>
        <div className="text-2xl font-semibold">{value}</div>
        {delta && <p className="text-xs text-emerald-400 mt-1">{delta}</p>}
      </CardContent>
    </Card>
  );
}
