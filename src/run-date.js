export function dateKey(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

export function tomorrowKey(now = new Date()) {
  const tomorrow = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
  return dateKey(tomorrow);
}

export function checkRunDate(manifest, expectedDate) {
  const orders = manifest.vehicles.flatMap((vehicle) => vehicle.orders);
  const missing = orders.filter((order) => !(order.scheduledDate instanceof Date) || !Number.isFinite(order.scheduledDate.getTime())).length;
  const dates = [...new Set(orders.filter((order) => order.scheduledDate instanceof Date && Number.isFinite(order.scheduledDate.getTime())).map((order) => dateKey(order.scheduledDate)))].sort();
  return { matches: Boolean(expectedDate) && missing === 0 && dates.length === 1 && dates[0] === expectedDate, dates, missing };
}
