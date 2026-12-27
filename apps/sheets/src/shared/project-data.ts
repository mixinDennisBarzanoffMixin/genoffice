/** What a sheet's queries ask of the project's data: the schemas the preload checks, free of workspace packages. */
import { z } from 'zod'

export const projectTargetSchema = z
  .object({
    source: z.string().min(1).max(200),
    table: z.object({ schema: z.string().min(1).max(255), table: z.string().min(1).max(255) }).strict().optional(),
    dataset: z.string().min(1).max(200).optional(),
  })
  .strict()

/** The project's data connections, or null where the editor has no project. */
export const projectSourcesSchema = z
  .array(z.object({ source: z.string(), name: z.string() }).strict())
  .nullable()

export const projectTablesRequestSchema = z.object({ source: z.string().min(1).max(200) }).strict()

export const projectTablesSchema = z
  .object({
    tables: z.array(z.object({ schema: z.string(), table: z.string() }).strict()),
    datasets: z.array(z.object({ dataset: z.string(), name: z.string() }).strict()),
  })
  .strict()

export const projectRowsSchema = z.discriminatedUnion('ok', [
  z
    .object({ ok: z.literal(true), headers: z.array(z.string()), rows: z.array(z.array(z.string())), truncated: z.boolean() })
    .strict(),
  z.object({ ok: z.literal(false), message: z.string() }).strict(),
])

export type ProjectSources = z.infer<typeof projectSourcesSchema>
export type ProjectTables = z.infer<typeof projectTablesSchema>
export type ProjectRows = z.infer<typeof projectRowsSchema>
