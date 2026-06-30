/// <reference types="vite/client" />

import type { TeamsArchiveApi } from "../shared/types";

declare global {
  interface Window {
    teamsArchive: TeamsArchiveApi;
  }
}
