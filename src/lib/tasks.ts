import { z } from "zod";
import { mercadoPagoWriteResult as sheetWriteResult } from "./mercado-pago-writes";
import { TASK_PRIORITIES, type Env, type PersonalTaskInput, type PersonalTaskUpdate } from "./types";

export const taskId = z.uuid();
export const taskFields = {
  title: z.string().trim().min(1).max(120),
  notes: z.string().trim().max(1000),
  dueTime: z.union([z.literal(""), z.iso.time({ precision: -1 })]),
  reminderMinutes: z.enum(["", "0", "5", "10", "15", "30", "60", "1440"]),
  dueDate: z.union([z.literal(""), z.iso.date()]),
  assigneeId: z.string().trim().max(128),
  priority: z.enum(TASK_PRIORITIES)
};
export const taskCreate = z.strictObject({
  id: taskId,
  title: taskFields.title,
  notes: taskFields.notes.default(""),
  dueDate: taskFields.dueDate.default(""),
  dueTime: taskFields.dueTime.default(""),
  reminderMinutes: taskFields.reminderMinutes.default(""),
  assigneeId: taskFields.assigneeId.optional(),
  priority: taskFields.priority.optional()
});
export const taskPatch = z.strictObject({ ...taskFields, completed: z.boolean() }).partial()
  .refine((value) => Object.values(value).some((field) => field !== undefined));

function taskWriter(env: Env) {
  return env.MERCADO_PAGO_WRITES.getByName(`tasks:${env.SPREADSHEET_ID}`);
}

export function saveTask(env: Env, ownerId: string, id: string, input: PersonalTaskInput) {
  return sheetWriteResult(taskWriter(env).createTask(ownerId, id, input));
}

export function patchTask(env: Env, ownerId: string, id: string, patch: PersonalTaskUpdate) {
  return sheetWriteResult(taskWriter(env).updateTask(ownerId, id, patch));
}
