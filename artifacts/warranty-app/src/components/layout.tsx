import { Link, useLocation } from "wouter";
import { LayoutDashboard, UploadCloud, ShieldAlert, Cpu } from "lucide-react";

export function Layout({ children }: { children: React.ReactNode }) {
  const [location] = useLocation();

  const navItems = [
    { href: "/dashboard", label: "Dashboard", icon: LayoutDashboard },
    { href: "/upload", label: "Upload Case", icon: UploadCloud },
  ];

  return (
    <div className="flex min-h-[100dvh] w-full bg-muted/30">
      <aside className="w-64 flex-shrink-0 border-r bg-sidebar text-sidebar-foreground flex flex-col">
        <div className="h-16 flex items-center px-6 border-b border-sidebar-border gap-3 font-semibold text-lg tracking-tight">
          <Cpu className="w-5 h-5 text-sidebar-primary" />
          <span>AutoQA Pre-Analysis</span>
        </div>
        <nav className="flex-1 overflow-y-auto py-4 px-3 flex flex-col gap-1">
          {navItems.map((item) => {
            const isActive = location.startsWith(item.href);
            const Icon = item.icon;
            return (
              <Link
                key={item.href}
                href={item.href}
                className={`flex items-center gap-3 px-3 py-2.5 rounded-md text-sm font-medium transition-colors ${
                  isActive
                    ? "bg-sidebar-accent text-sidebar-accent-foreground"
                    : "text-sidebar-foreground/70 hover:bg-sidebar-accent/50 hover:text-sidebar-foreground"
                }`}
                data-testid={`nav-${item.label.toLowerCase().replace(/\s+/g, "-")}`}
              >
                <Icon className="w-4 h-4" />
                {item.label}
              </Link>
            );
          })}
        </nav>
        <div className="p-4 border-t border-sidebar-border text-xs text-sidebar-foreground/50">
          <div className="flex items-center gap-2 mb-2">
            <ShieldAlert className="w-4 h-4" />
            <span>High Stakes QA Tool</span>
          </div>
          <p>Authorized Personnel Only</p>
        </div>
      </aside>
      <main className="flex-1 flex flex-col min-w-0 overflow-hidden bg-background">
        <header className="h-16 flex items-center px-8 border-b bg-card">
          <h2 className="text-sm font-medium text-muted-foreground uppercase tracking-wider">
            {location.startsWith("/dashboard") ? "Case Dashboard" : location.startsWith("/upload") ? "Upload Dealer Report" : location.startsWith("/case") ? "Case Details" : "AutoQA"}
          </h2>
        </header>
        <div className="flex-1 overflow-auto p-8">
          <div className="max-w-6xl mx-auto">
            {children}
          </div>
        </div>
      </main>
    </div>
  );
}