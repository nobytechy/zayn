// The left menu. Adding a page later = one line here + one <Route> in App.tsx.
import type { IconName } from "../components/Icon";

export interface NavItem { to: string; label: string; icon: IconName; count?: "alerts" }
export interface NavGroup { title: string; items: NavItem[] }

export const nav: NavGroup[] = [
  { title: "Overview", items: [{ to: "/", label: "Dashboard", icon: "home" }] },
  {
    title: "Monitoring",
    items: [
      { to: "/alerts", label: "Alerts", icon: "alert", count: "alerts" },
      { to: "/reports", label: "Reports", icon: "report" },
      { to: "/workbooks", label: "Workbooks", icon: "book" },
      { to: "/staff", label: "Staff", icon: "user" },
      { to: "/branches", label: "Branches", icon: "home" },
    ],
  },
  {
    title: "Setup",
    items: [
      { to: "/rules", label: "Rules", icon: "spark" },
      { to: "/pcs", label: "PCs", icon: "pc" },
      { to: "/pcs/connect", label: "Connect a PC", icon: "plus" },
      { to: "/settings", label: "Settings", icon: "gear" },
    ],
  },
];

/** Title for the top bar, from the address. */
export function titleFor(path: string): string {
  if (path.startsWith("/reports/")) return "Report";
  if (path.startsWith("/pcs/connect")) return "Connect a PC";
  if (path.startsWith("/settings/pin")) return "PIN";
  if (path.startsWith("/rules/new")) return "Add a rule";
  if (/^\/pcs\/[^/]+/.test(path)) return "Edit PC";
  for (const g of nav) for (const i of g.items) if (i.to === path) return i.label;
  return "Zayn";
}
