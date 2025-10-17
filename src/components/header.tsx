"use client";

import { Menu } from "lucide-react";
import { ThemeToggleButton } from "./theme-toggle";
import { useState } from "react";
import Link from "next/link";
import { LayoutDashboard, BarChart3, TrendingUp, Users, Package, Settings } from "lucide-react";
import { Input } from "@/components/ui/input";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Avatar, AvatarFallback } from "@/components/ui/avatar";

const navItems = [
  { label: "Dashboard", href: "/", icon: LayoutDashboard },
  { label: "Analytics", href: "/analytics", icon: BarChart3 },
  { label: "Sales", href: "/sales", icon: TrendingUp },
  { label: "Customers", href: "/customers", icon: Users },
  { label: "Products", href: "/products", icon: Package },
  { label: "Settings", href: "/settings", icon: Settings },
];

export function Header() {
  const [open, setOpen] = useState(false);

  return (
    <header className="sticky top-0 z-40 border-b border-border bg-background/70 backdrop-blur supports-[backdrop-filter]:bg-background/70">
      <div className="flex h-14 items-center gap-3 px-4">
        <button
          type="button"
          onClick={() => setOpen(true)}
          className="md:hidden inline-flex h-9 w-9 items-center justify-center rounded-md border border-border bg-card text-foreground hover:bg-white/5"
          aria-label="Open menu"
        >
          <Menu className="h-4 w-4" />
        </button>
        <div className="relative ml-auto md:ml-0 hidden md:block">
          <Input placeholder="Search..." className="w-[320px]" />
        </div>
        <div className="ml-auto flex items-center gap-2">
          <ThemeToggleButton />
          <DropdownMenu>
            <DropdownMenuTrigger>
              <Avatar>
                <AvatarFallback>DA</AvatarFallback>
              </Avatar>
            </DropdownMenuTrigger>
            <DropdownMenuContent align="end">
              <DropdownMenuLabel>My Account</DropdownMenuLabel>
              <DropdownMenuSeparator />
              <DropdownMenuItem>Profile</DropdownMenuItem>
              <DropdownMenuItem>Billing</DropdownMenuItem>
              <DropdownMenuItem>Settings</DropdownMenuItem>
              <DropdownMenuSeparator />
              <DropdownMenuItem>Logout</DropdownMenuItem>
            </DropdownMenuContent>
          </DropdownMenu>
        </div>
      </div>

      {/* Mobile Drawer */}
      {open && (
        <div className="fixed inset-0 z-50 md:hidden" aria-modal onClick={() => setOpen(false)}>
          <div className="absolute inset-0 bg-black/40" />
          <aside
            className="absolute left-0 top-0 h-full w-72 border-r border-border bg-card p-3"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="h-14 px-2 flex items-center border-b border-border">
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
                    onClick={() => setOpen(false)}
                    className={
                      (isActive
                        ? "bg-white/10 text-white"
                        : "text-foreground/80 hover:bg-white/5 hover:text-foreground") +
                      " group flex items-center gap-3 rounded-md px-3 py-2 text-sm"
                    }
                  >
                    <Icon className="h-4 w-4 opacity-90" />
                    <span>{item.label}</span>
                  </Link>
                );
              })}
            </nav>
          </aside>
        </div>
      )}
    </header>
  );
}
