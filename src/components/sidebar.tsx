"use client";

import Link from "next/link";
import { LayoutDashboard, BarChart3, TrendingUp, Users, Package, Settings } from "lucide-react";
import clsx from "clsx";

const navItems = [
  { label: "Dashboard", href: "/", icon: LayoutDashboard },
  { label: "Analytics", href: "/analytics", icon: BarChart3 },
  { label: "Sales", href: "/sales", icon: TrendingUp },
  { label: "Customers", href: "/customers", icon: Users },
  { label: "Products", href: "/products", icon: Package },
  { label: "Settings", href: "/settings", icon: Settings },
];

export function Sidebar() {
  return (
    <aside className="hidden md:flex w-64 shrink-0 flex-col border-r border-border bg-card/60 backdrop-blur supports-[backdrop-filter]:bg-card/60">
      <div className="h-14 px-4 flex items-center border-b border-border">
        <span className="text-sm font-semibold tracking-wide">Dark Admin</span>
      </div>
      <nav className="p-2 space-y-1">
        {navItems.map((item) => {
          const Icon = item.icon;
          const isActive = item.label === "Dashboard";
          return (
            <Link
              key={item.label}
              href={item.href}
              className={clsx(
                "group flex items-center gap-3 rounded-md px-3 py-2 text-sm",
                isActive
                  ? "bg-white/10 text-white"
                  : "text-foreground/80 hover:bg-white/5 hover:text-foreground"
              )}
            >
              <Icon className="h-4 w-4 opacity-90" />
              <span>{item.label}</span>
            </Link>
          );
        })}
      </nav>
      <div className="mt-auto p-3 text-xs text-foreground/50">
        <div className="rounded-md border border-border bg-card p-3">
          <p className="leading-relaxed">
            Welcome back! Check your KPIs and latest activity.
          </p>
        </div>
      </div>
    </aside>
  );
}
