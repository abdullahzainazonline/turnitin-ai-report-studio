export function generateSubmissionId(): string {
  const accountId = 4674;
  const nineDigits = Math.floor(100000000 + Math.random() * 899999999);
  return `trn:oid:::${accountId}:${nineDigits}`;
}

export function formatTurnitinDate(date: Date, offsetHours = 5): string {
  // Shift date by requested GMT offset
  const utcMs = date.getTime() + date.getTimezoneOffset() * 60000;
  const local = new Date(utcMs + offsetHours * 3600000);

  const months = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
  ];
  const mon = months[local.getMonth()];
  const day = local.getDate();
  const year = local.getFullYear();

  let hours = local.getHours();
  const ampm = hours >= 12 ? "PM" : "AM";
  hours = hours % 12;
  if (hours === 0) hours = 12;
  const mins = String(local.getMinutes()).padStart(2, "0");

  const sign = offsetHours >= 0 ? "+" : "-";
  const absOff = Math.abs(offsetHours);
  const offsetLabel = Number.isInteger(absOff)
    ? `GMT${sign}${absOff}`
    : `GMT${sign}${Math.floor(absOff)}:${String(Math.round((absOff % 1) * 60)).padStart(2, "0")}`;

  return `${mon} ${day}, ${year}, ${hours}:${mins} ${ampm} ${offsetLabel}`;
}

export function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(1)} KB`;
  const mb = kb / 1024;
  return `${mb.toFixed(2)} MB`;
}
