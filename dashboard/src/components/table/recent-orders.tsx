import clsx from "clsx";

const orders = [
  { id: "#1021", customer: "Eleanor Pena", status: "Paid", amount: "$1,200.00", date: "Oct 1, 2025" },
  { id: "#1020", customer: "Cody Fisher", status: "Pending", amount: "$340.00", date: "Sep 30, 2025" },
  { id: "#1019", customer: "Jenny Wilson", status: "Paid", amount: "$980.00", date: "Sep 29, 2025" },
  { id: "#1018", customer: "Wade Warren", status: "Refunded", amount: "$120.00", date: "Sep 28, 2025" },
  { id: "#1017", customer: "Theresa Webb", status: "Paid", amount: "$520.00", date: "Sep 27, 2025" },
];

function StatusBadge({ status }: { status: string }) {
  const color =
    status === "Paid" ? "text-emerald-400 bg-emerald-400/10" :
    status === "Pending" ? "text-amber-400 bg-amber-400/10" :
    "text-rose-400 bg-rose-400/10";

  return (
    <span className={clsx("inline-flex items-center rounded-full px-2 py-0.5 text-xs", color)}>
      {status}
    </span>
  );
}

export function RecentOrdersCard({ className }: { className?: string }) {
  return (
    <div className={clsx("rounded-xl border border-border bg-card p-4", className)}>
      <div className="mb-3 flex items-center justify-between">
        <h3 className="text-sm font-medium text-foreground/80">Recent Orders</h3>
        <div className="text-xs text-foreground/60">Last 5</div>
      </div>
      <div className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="text-foreground/60">
            <tr className="text-left">
              <th className="pb-2 font-medium">Order</th>
              <th className="pb-2 font-medium">Customer</th>
              <th className="pb-2 font-medium">Status</th>
              <th className="pb-2 font-medium">Amount</th>
              <th className="pb-2 font-medium">Date</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-border">
            {orders.map((o) => (
              <tr key={o.id} className="hover:bg-white/5">
                <td className="py-2">{o.id}</td>
                <td className="py-2">{o.customer}</td>
                <td className="py-2"><StatusBadge status={o.status} /></td>
                <td className="py-2">{o.amount}</td>
                <td className="py-2">{o.date}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}
