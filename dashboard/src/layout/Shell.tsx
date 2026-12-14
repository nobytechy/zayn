// The frame around every page: left menu, top bar, and the page itself.
// Wide screens: the menu is always there. Phones and small screens: it slides in from the hamburger.
import { createContext, useContext, useEffect, useRef, useState } from "react";
import { NavLink, Outlet, useLocation, useNavigate } from "react-router";
import { ago, api } from "../api";
import type { Event } from "../api";
import { Icon } from "../components/Icon";
import { PoweredBy } from "../components/PoweredBy";
import { Badge } from "../components/ui";
import { useAuth, useData } from "../lib/data";
import { nav, titleFor } from "./nav";

/** Unseen alerts and reviews, shared by the bell, the menu count and the pages that mark them seen. */
interface Notices { unseen: Event[]; reload: () => void }
const NoticesContext = createContext<Notices>({ unseen: [], reload: () => undefined });
export const useNotices = () => useContext(NoticesContext);

export default function Shell() {
  const [open, setOpen] = useState(false);
  const { pathname } = useLocation();
  const { data, reload } = useData(() => api.events(true), [], 60_000);
  const unseen = data ?? [];

  // Every move closes the drawer and starts the new page at the top.
  useEffect(() => { setOpen(false); window.scrollTo(0, 0); }, [pathname]);

  return (
    <NoticesContext.Provider value={{ unseen, reload }}>
      <div className={`shell ${open ? "drawer-open" : ""}`}>
        <Sidebar alerts={unseen.length} onClose={() => setOpen(false)} />
        <div className="scrim" onClick={() => setOpen(false)} aria-hidden="true" />
        <div className="main">
          <Topbar title={titleFor(pathname)} onMenu={() => setOpen(true)} />
          <main className="content">
            <Outlet />
          </main>
        </div>
      </div>
    </NoticesContext.Provider>
  );
}

function Sidebar({ alerts, onClose }: { alerts: number; onClose: () => void }) {
  return (
    <aside className="sidebar" aria-label="Main menu">
      <div className="sidebar-brand">
        <img src="/zayn.svg" alt="" />
        <span>
          <b>Zayn</b>
          <small>Owner's dashboard</small>
        </span>
        <button className="icon-button only-small" onClick={onClose} aria-label="Close menu">
          <Icon name="close" />
        </button>
      </div>
      <nav>
        {nav.map((group) => (
          <div key={group.title} className="nav-group">
            <p className="nav-title">{group.title}</p>
            {group.items.map((item) => (
              <NavLink key={item.to} to={item.to} end className={({ isActive }) => `nav-item ${isActive ? "active" : ""}`}>
                <Icon name={item.icon} />
                <span>{item.label}</span>
                {item.count === "alerts" && alerts > 0 && <span className="nav-count">{alerts}</span>}
              </NavLink>
            ))}
          </div>
        ))}
      </nav>
      <div className="sidebar-foot">
        <span>Zayn for Excel</span>
        <PoweredBy className="on-dark" />
      </div>
    </aside>
  );
}

function Topbar({ title, onMenu }: { title: string; onMenu: () => void }) {
  const { signOut } = useAuth();
  return (
    <header className="topbar">
      <button className="icon-button only-small" onClick={onMenu} aria-label="Open menu">
        <Icon name="menu" />
      </button>
      <p className="topbar-title">{title}</p>
      <div className="topbar-right">
        <Notifications />
        <NavLink to="/settings" className="owner" title="Settings">
          <span className="avatar"><Icon name="user" size={18} /></span>
          <span className="only-wide">Owner</span>
        </NavLink>
        <button className="ghost signout" onClick={signOut}>
          <Icon name="out" size={18} /> <span className="only-wide">Sign out</span>
        </button>
      </div>
    </header>
  );
}

function Notifications() {
  const { unseen, reload } = useNotices();
  const { guard } = useAuth();
  const navigate = useNavigate();
  const [open, setOpen] = useState(false);
  const box = useRef<HTMLDivElement>(null);

  // Click anywhere else, or Escape, closes it.
  useEffect(() => {
    if (!open) return;
    const away = (e: MouseEvent) => { if (box.current && !box.current.contains(e.target as Node)) setOpen(false); };
    const esc = (e: KeyboardEvent) => { if (e.key === "Escape") setOpen(false); };
    document.addEventListener("mousedown", away);
    document.addEventListener("keydown", esc);
    return () => { document.removeEventListener("mousedown", away); document.removeEventListener("keydown", esc); };
  }, [open]);

  const openOne = async (e: Event) => {
    setOpen(false);
    await guard(api.seen(e.id)).catch(() => undefined);
    reload();
    navigate(e.session_id ? `/reports/${e.session_id}` : "/alerts");
  };
  const allSeen = async () => {
    await guard(api.seenAll()).catch(() => undefined);
    reload();
  };

  return (
    <div className="notifications" ref={box}>
      <button className="icon-button bell" onClick={() => setOpen(!open)} aria-label={`Notifications: ${unseen.length} new`} aria-expanded={open}>
        <Icon name="bell" />
        {unseen.length > 0 && <span className="bell-count">{unseen.length > 9 ? "9+" : unseen.length}</span>}
      </button>
      {open && (
        <div className="dropdown" role="dialog" aria-label="Notifications">
          <header>
            <b>Notifications</b>
            {unseen.length > 0 && <button className="link" onClick={allSeen}>Mark all as seen</button>}
          </header>
          {unseen.length === 0 && <p className="dropdown-empty"><Icon name="check" /> You're all caught up.</p>}
          <ul>
            {unseen.slice(0, 8).map((e) => (
              <li key={e.id}>
                <button onClick={() => openOne(e)}>
                  <Badge level={e.level} />
                  <span className="dropdown-text">
                    <span>{e.title}</span>
                    <small>{ago(e.at)}</small>
                  </span>
                </button>
              </li>
            ))}
          </ul>
          <footer><button className="link" onClick={() => { setOpen(false); navigate("/alerts"); }}>See all alerts</button></footer>
        </div>
      )}
    </div>
  );
}
