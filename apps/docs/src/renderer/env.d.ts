/// <reference types="vite/client" />

import type { DesktopApi } from '../shared/ipc'
import type { ProjectApi } from '@genoffice/project-store'

declare global {
  interface Window {
    desktop: DesktopApi
    projectApi: ProjectApi
  }
  interface Clipboard {
    /** Chromium gives these formats as they were written, without its cleaning */
    read(options: { unsanitized: string[] }): Promise<ClipboardItem[]>
  }
}

export {}
