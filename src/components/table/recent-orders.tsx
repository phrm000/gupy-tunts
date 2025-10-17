import clsx from "clsx";
import {
  Table,
  TableBody,
  TableCaption,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";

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
    <Card className={clsx(className)}>
      <CardHeader className="mb-0 pb-0">
        <div className="mb-3 flex items-center justify-between">
          <CardTitle className="text-sm font-medium text-muted-foreground">Recent Orders</CardTitle>
          <div className="text-xs text-muted-foreground">Last 5</div>
        </div>
      </CardHeader>
      <CardContent className="overflow-x-auto">
        <Table>
          <TableHeader>
            <TableRow>
              <TableHead>Order</TableHead>
              <TableHead>Customer</TableHead>
              <TableHead>Status</TableHead>
              <TableHead>Amount</TableHead>
              <TableHead>Date</TableHead>
            </TableRow>
          </TableHeader>
          <TableBody>
            {orders.map((o) => (
              <TableRow key={o.id}>
                <TableCell>{o.id}</TableCell>
                <TableCell>{o.customer}</TableCell>
                <TableCell>
                  <StatusBadge status={o.status} />
                </TableCell>
                <TableCell>{o.amount}</TableCell>
                <TableCell>{o.date}</TableCell>
              </TableRow>
            ))}
          </TableBody>
          <TableCaption className="sr-only">Recent orders list</TableCaption>
        </Table>
      </CardContent>
    </Card>
  );
}
