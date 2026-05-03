# Security Specification

## Data Invariants
1. A `PublishedTest` must have a unique ID and at least one question.
2. A `TestHistory` must refer to a valid test or have the questions embedded (as in the blueprint).
3. Timestamps must be server-validated.
4. IDs must follow strict naming conventions.

## The Dirty Dozen Payloads
1. **ID Poisoning**: Attempt to create a test with a 2KB string as ID.
2. **Shadow Field**: Create a test with `isAdmin: true`.
3. **Type Poisoning**: Sending `questions: "none"` instead of an array.
4. **Empty Test**: Creating a test with zero questions.
5. **Unauthorized Delete**: Anonymous user trying to delete a test they didn't create (hard to track without auth, so delete is forbidden for now).
6. **Timestamp Spoofing**: Sending a `createdAt` date from 1990.
7. **Score Fraud**: Submitting a result with a score of 1000% when only 10 questions exist.
8. **Malicious Regex**: Document ID with null bytes or script tags.
9. **Relational Ghost**: Creating a history item for a non-existent test (if using references).
10. **Immutable Hijack**: Attempting to change the `subject` of a published test.
11. **Large Payload**: Sending a 10MB string in `explanation`.
12. **Status Bypass**: (Not applicable here as no complex status transitions yet).

## Test Runner
(Tests would be implemented in `firestore.rules.test.ts` if a separate test environment was set up, but I will simulate the logic in the rules).
