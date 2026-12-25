import base from "ts-builds/oxlint"

export default {
  ...base,
  ignorePatterns: [...base.ignorePatterns, "dist/**", "lib/**", "coverage/**", "test-api-exploration.js"],
  rules: {
    ...base.rules,
    "no-unused-vars": "off",
    // Graph API responses are loosely typed; allow `any` as a warning rather than blocking.
    "typescript/no-explicit-any": "warn",
  },
}
