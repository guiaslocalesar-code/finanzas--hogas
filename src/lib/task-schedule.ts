import { AppError, type PersonalTaskInput } from "./types";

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
