import test from "node:test";
import assert from "node:assert/strict";
import {
  DEFAULT_PROFILE,
  MAX_DISPLAY_NAME_LENGTH,
  PROFILE_STORAGE_KEY,
  greetingForDate,
  greetingForHour,
  loadProfile,
  normalizeProfile,
  profileInitials,
  saveProfile,
} from "../src/localProfile.ts";

function makeStorage(initial = {}) {
  const data = new Map(Object.entries(initial));
  return {
    data,
    getItem(key) {
      return data.has(key) ? data.get(key) : null;
    },
    setItem(key, value) {
      data.set(key, String(value));
    },
  };
}

test("profile defaults and normalization are bounded", () => {
  assert.deepEqual(DEFAULT_PROFILE, { displayName: "" });
  assert.deepEqual(normalizeProfile(null), DEFAULT_PROFILE);
  assert.deepEqual(normalizeProfile({ displayName: "  Alex Morgan  " }), { displayName: "Alex Morgan" });
  assert.deepEqual(normalizeProfile({ displayName: 42 }), DEFAULT_PROFILE);
  assert.equal(normalizeProfile({ displayName: "x".repeat(200) }).displayName.length, MAX_DISPLAY_NAME_LENGTH);
});

test("profile storage loads and saves safely", () => {
  const storage = makeStorage();
  assert.deepEqual(loadProfile(storage), DEFAULT_PROFILE);
  assert.equal(saveProfile({ displayName: "  Sam  " }, storage), true);
  assert.equal(storage.data.get(PROFILE_STORAGE_KEY), JSON.stringify({ displayName: "Sam" }));
  assert.deepEqual(loadProfile(storage), { displayName: "Sam" });

  const corrupt = makeStorage({ [PROFILE_STORAGE_KEY]: "{bad" });
  assert.deepEqual(loadProfile(corrupt), DEFAULT_PROFILE);

  const throwing = {
    getItem() {
      throw new Error("blocked");
    },
    setItem() {
      throw new Error("blocked");
    },
  };
  assert.deepEqual(loadProfile(throwing), DEFAULT_PROFILE);
  assert.equal(saveProfile({ displayName: "Alex" }, throwing), false);
  assert.deepEqual(loadProfile(null), DEFAULT_PROFILE);
  assert.equal(saveProfile({ displayName: "Alex" }, null), false);
});

test("initials and greetings are deterministic", () => {
  assert.equal(profileInitials(""), "SD");
  assert.equal(profileInitials("Alex"), "AL");
  assert.equal(profileInitials("Alex Morgan"), "AM");
  assert.equal(profileInitials("  alex   van   morgan "), "AM");

  assert.equal(greetingForHour(9), "Good morning");
  assert.equal(greetingForHour(9, "  Alex "), "Good morning, Alex");
  assert.equal(greetingForHour(12), "Good afternoon");
  assert.equal(greetingForHour(17, "Sam"), "Good afternoon, Sam");
  assert.equal(greetingForHour(18), "Good evening");
  assert.equal(greetingForHour(2), "Good evening");
  assert.equal(greetingForHour(Number.NaN, "Alex"), "Good morning, Alex");
  assert.equal(greetingForDate(new Date(2026, 0, 5, 20, 0), "Alex"), "Good evening, Alex");
  assert.equal(greetingForDate(new Date(Number.NaN), "Alex"), "Good morning, Alex");
});
