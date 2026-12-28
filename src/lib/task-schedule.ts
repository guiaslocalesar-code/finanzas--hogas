import { AppError, type PersonalTaskInput, type PersonalTaskRecord } from "./types";

// Fixed household time zone. Persist wall time separately from the UTC delivery receipt.
export const taskZone = "America/Argentina/Buenos_Aires";

export function validateSchedule(input: PersonalTaskInput) {
  if ((input.dueTime && !input.dueDate) || (input.reminderMinutes && !input.dueTime)) {
    throw new AppError("validate", "La hora requiere fecha y el aviso requiere hora.", undefined, 400);
  }
}

export function reminderAt(input: PersonalTaskInput) {
  if (!input.dueDate || !input.dueTime || !input.reminderMinutes) return "";
  const due = Date.parse(`${input.dueDate}T${input.dueTime}:00-03:00`);
  return new Date(due - Number(input.reminderMinutes) * 60000).toISOString();
}

export function taskReminders(tasks: PersonalTaskRecord[], now = new Date().toISOString()) {
  return tasks.flatMap(task => {
    if (task.completedAt || task.notifiedAt) return [];
    const avisoUTC = reminderAt(task);
    if (!avisoUTC) return [];
    return [{ tareaId: task.id, titulo: task.title, fechaLimite: task.dueDate, hora: task.dueTime,
      avisoUTC, listoParaAvisar: avisoUTC <= now }];
  }).sort((a, b) => a.avisoUTC.localeCompare(b.avisoUTC));
}
