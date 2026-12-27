/**
 * The project data a host offers its sheet queries. The desktop app has no
 * project, so it offers none; a web host replaces this module.
 */
import type { ProjectRows, ProjectSources, ProjectTables } from '../shared/desktop-api'

export async function projectSources(): Promise<ProjectSources> {
  return null
}

export async function projectTables(_source: string): Promise<ProjectTables> {
  throw new Error('This editor has no project data')
}

export async function projectRows(_target: {
  source: string
  table?: { schema: string; table: string } | undefined
  dataset?: string | undefined
}): Promise<ProjectRows> {
  throw new Error('This editor has no project data')
}
