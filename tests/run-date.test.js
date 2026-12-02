import { expect, test } from "vitest";
import { checkRunDate, tomorrowKey } from "../src/run-date.js";
const manifest = (...dates) => ({vehicles:[{orders:dates.map((scheduledDate) => ({scheduledDate}))}]});
test("tomorrow rolls over months and years using local calendar dates", () => {
  expect(tomorrowKey(new Date(2026,11,31,23,30))).toBe("2027-01-01");
});
test("requires every order to match the selected run date", () => {
  expect(checkRunDate(manifest(new Date(2026,11,3)),"2026-12-03").matches).toBe(true);
  expect(checkRunDate(manifest(new Date(2026,11,2)),"2026-12-03").matches).toBe(false);
  expect(checkRunDate(manifest(new Date(2026,11,3),new Date(2026,11,4)),"2026-12-03").matches).toBe(false);
  expect(checkRunDate(manifest(null),"2026-12-03")).toEqual({matches:false,dates:[],missing:1});
});
