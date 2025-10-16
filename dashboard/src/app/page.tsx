import { KpiCard } from "@/components/cards/kpi-card";
import { DollarSign, Users, ShoppingBag, TrendingUp } from "lucide-react";
import { LineChartCard } from "@/components/charts/line-chart";
import { BarChartCard } from "@/components/charts/bar-chart";
import { RecentOrdersCard } from "@/components/table/recent-orders";

export default function Home() {
  return (
    <div className="space-y-6">
      <h1 className="text-lg font-semibold tracking-tight">Dashboard</h1>

      <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
        <KpiCard title="Total Revenue" value="$45,231" delta="▲ 12.3% from last week" icon={<DollarSign className="h-4 w-4 text-emerald-400" />} />
        <KpiCard title="New Customers" value="1,245" delta="▲ 5.8% from last week" icon={<Users className="h-4 w-4 text-sky-400" />} />
        <KpiCard title="Orders" value="3,582" delta="▼ 1.2% from last week" icon={<ShoppingBag className="h-4 w-4 text-amber-400" />} />
        <KpiCard title="Conversion" value="3.12%" delta="▲ 0.4% from last week" icon={<TrendingUp className="h-4 w-4 text-violet-400" />} />
      </div>

      <div className="grid gap-4 lg:grid-cols-3">
        <LineChartCard className="lg:col-span-2" />
        <BarChartCard />
      </div>

      <RecentOrdersCard />
    </div>
  );
}
