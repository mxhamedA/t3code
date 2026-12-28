import { SidebarInset } from "~/components/ui/sidebar";

import { TeamsAdminWorkspace } from "./TeamsAdminWorkspace";

export function TeamsAdminPage() {
  return (
    <SidebarInset className="flex h-full min-h-0 min-w-0 flex-1 flex-col overflow-hidden">
      <TeamsAdminWorkspace mode="page" />
    </SidebarInset>
  );
}

export function TeamsAdminPanelSurface() {
  return <TeamsAdminWorkspace mode="panel" />;
}
