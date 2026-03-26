# Schema Changelog

This document tracks all changes made to the interview classification schema (`config/schema.json`) across iterative coding rounds. Each version corresponds to a processed interview and subsequent refinement based on inter-coder agreement review.

---

## v1.0 — Baseline (2026-03-08)

**Transcript analyzed:** None (initial setup)  
**Agreement:** N/A  

Initial schema created from the Interview Guide Amendment document. Contains 6 sections, 41 questions, and 103 cognitive probes. Global instructions provide basic semantic matching guidance.

**Schema snapshot:** `config/snapshots/schema_v1.0_baseline.json`

---

## v1.1 — Post-Run 1 (2026-03-08)

**Transcript analyzed:** plPW1Zf1_processedTranscription  
**Agreement (Run 1, schema v1.0):** 31.8% (7 correct, 0 incorrect, 15 missed)  
**Key finding:** Claude had perfect accuracy on identified items but very low recall — it missed 15 items entirely.

**Schema snapshot:** `config/snapshots/schema_v1.1.json`

### Changes

#### 1. Global Instructions — Expanded for Recall

Added 12 new instruction lines addressing the core problem: Claude was too conservative. Key additions:

- **Be inclusive, not conservative.** Include items at low confidence rather than omitting them.
- **Interviewer statements count as probes.** "Tell me more about that mental block" is a probe even though it's not phrased as a question.
- **Reflective summaries count as probes.** "So you felt shame but found it helpful" prompts a substantive response.
- **Ad-hoc probe naming convention:** Use `PARENTQ_PADHOC1`, `PARENTQ_PADHOC2`, etc. for unscripted follow-ups.
- **Interviewer identified as Jack.**
- **Long exchanges map to one question.** A 10-minute conversation about program barriers all falls under Q2c.

#### 2. Q2c (Barriers to Participation) — Major Expansion

This question accounted for **8 of 15 missed items**. The interviewer phrased it as "can you tell me about your experience with SNAP or Medicaid" rather than using the word "barriers." The resulting conversation covered application difficulties, shame/stigma, information gaps, family experiences, and benefits received — all of which are Q2c content.

Added detailed `additional_instructions` explaining the scope of this question and that all follow-ups within the exchange should be classified as Q2c probes.

#### 3. Q3b (Nonprofit Trust) — Phrasing Guidance

The interviewer asked: "do you think that if somebody is coming to your door as a representative of a nonprofit, would that be somebody you can trust in your neighborhood?" This is semantically Q3b but phrased very differently. Added example alternate phrasing.

#### 4. Q1b (AI Familiarity) — Probe Distinction

The interviewer pushed beyond "what does AI do" to "what do you think AI IS" — a deeper comprehension probe. Added note to classify this distinction.

#### 5. Vignette — Additional Probe Patterns

Added: interviewer may ask "did you find that easy or difficult to answer?" after the vignette response. Also noted that follow-up concerns about AI accuracy and confidentiality are vignette probes.

---

## v1.2 — Post-Run 2 (2026-03-08)

**Transcript analyzed:** YTQr8m03_refined_transcript  
**Agreement (Run 2, schema v1.1):** 81.8% (18 correct, 4 incorrect, 0 missed)  
**Key finding:** Recall problem solved (0 missed items, up from 15). All 4 errors were vignette boundary and probe attribution issues.

**Schema snapshot:** `config/snapshots/schema_v1.2.json`

### Changes

#### 1. Global Instructions — Probe Matching Priority

Added rule: when a follow-up matches an existing guide probe, ALWAYS use the guide's probe_id rather than creating a PADHOC ID. Before assigning PADHOC, check all probes for the parent question AND nearby questions.

#### 2. Global Instructions — Cross-Section Probe Attribution

Added rule: attribute probes by WHAT they're about, not WHERE they appear in the conversation. Example: a question about nonprofit legitimacy during the vignette discussion belongs to Q11 or Q-NC5, not to the VIGNETTE.

#### 3. Global Instructions — Response Boundary Rules

Added rule: each item's respondent_answer should contain ONLY the response to that specific item. The vignette reading is a separate item from the respondent's answer to the post-vignette question (Q7/Q8/Q-NC2). When the respondent begins answering the next question immediately after the vignette, split into separate items.

#### 4. VIGNETTE — Boundary and Probe Matching

Expanded instructions with specific guidance: vignette item = reading the scenario aloud (respondent_answer should be empty/minimal). Encrypted database questions = VIG_P5 not PADHOC. Nonprofit trust/legitimacy questions = Q11 or Q-NC5 not VIGNETTE.

#### 5. Q11 and Q-NC5 — Implicit Coverage

Added instructions to both: these questions may not be asked explicitly. The interviewer often covers their content through probes during the vignette discussion. Classify under Q11/Q-NC5 and note they were not asked directly.

---

## v1.3 — Post-Run 3 (2026-03-08)

**Transcript analyzed:** osM58QEC_refined_transcript  
**Agreement (Run 3, schema v1.2):** 86.4% (19 correct, 0 incorrect, 3 missed)  
**Key finding:** Zero misclassifications. All 3 missed items were short confirmatory/clarifying questions during the Q2c exchange that Claude skipped due to brevity.

**Schema snapshot:** `config/snapshots/schema_v1.3.json`

### Changes

#### 1. Global Instructions — Short Confirmatory Probes

Added new bullet: short confirmatory and clarifying questions count as probes when they confirm important factual details or prompt a response. Examples: "so at the time you were homeless, is that right?", "is that when you moved into Section 8?", "so you didn't know you were applying for that?" These are brief but they elicit confirmation of key details. Explicitly states: do NOT skip them just because they are short.

#### 2. Q2c (Barriers) — Confirmatory Probe Examples

Expanded instructions with specific examples of short confirmatory questions that appear during the barriers exchange and should be classified as Q2c ad-hoc probes.

---

## v1.4 — Post-Run 4 (2026-03-08)

**Transcript analyzed:** x9bgu10a_refined_transcript  
**Agreement (Run 4, schema v1.3):** 78.9% (30 correct, 5 incorrect, 3 missed)  
**Key finding:** Dip in agreement on a more complex transcript (38 items). New error categories: Q2a/Q2b confusion, topic shift blindness (Q1 content stuck under Q2c, Q11 content stuck under Q-C4), and missed tangential probes about employment.

**Schema snapshot:** `config/snapshots/schema_v1.4.json`

### Changes

#### 1. Global Instructions — Topic Shift Detection

Added new instruction block: when the interviewer changes subject mid-exchange, assign the probe to the guide question matching the NEW topic. Examples: tech/computer questions during Q2c = Q1; trust/provider questions during Q-C4 = Q11.

#### 2. Q2a — Distinction from Q2b

Added instructions: Q2a is a YES/NO screening question. "Which programs have you used?" is Q2b, not a Q2a ad-hoc probe.

#### 3. Q2b — Conversational Phrasings

Added common interviewer phrasings that should be recognized as Q2b: "which ones have you had experience with?", "which programs have you used or are using?"

#### 4. Q1 — Out-of-Order Appearance

Added instructions: Q1 content (tech confidence, device preference, computer skills) may appear during the Q2c barriers exchange. Classify under Q1 regardless of position in conversation.

#### 5. Q2c — Tangential Probes and Topic Shift Caveat

Added: employment/job-related follow-ups during the barriers discussion are Q2c probes. But if the interviewer pivots to tech/computer skills, that shifts to Q1.

#### 6. Q11 — Closing Block Coverage

Expanded: trust/provider questions can appear during the closing block (Q-C4 area), not just during the vignette. "Would you use this if it wasn't from a nonprofit?" is Q11 content.

---

## v1.5 — Post-Runs 5 & 6 (2026-03-08)

**Transcripts analyzed:** kUajyL5y_refined_transcript, l69qvxki_refined_transcript  
**Agreement (Run 5, schema v1.4):** 92.3% (24 correct, 2 incorrect, 0 missed) — TARGET ZONE  
**Agreement (Run 6, schema v1.4):** 85.7% (18 correct, 3 incorrect, 0 missed)  
**Key finding:** First run in target zone. Remaining errors are classification precision: Q2b/Q2c boundary, Q2c question-vs-probe, AI perception as vignette probe, and Q-C3 vs VIG_P6.

**Schema snapshot:** `config/snapshots/schema_v1.5.json`

### Changes

#### 1. Q2b — Boundary with Q2c

Clarified: "which was the most difficult?" is Q2c (barriers), not Q2b (program listing). Q2b is strictly about listing which programs were used.

#### 2. Q2c — One Question, Many Probes

Added: Q2c should appear as exactly ONE question item. All follow-up questions during the barriers exchange are PROBES under Q2c (Q2c_PADHOC), not additional Q2c question entries.

#### 3. Q1b — AI Perception During Vignette

Expanded: questions about positive/negative feelings toward AI, AI associations (Terminator, robots), and AI perception that arise during or after the vignette discussion are Q1b content, not vignette probes.

#### 4. Q-C3 — Distinction from VIG_P6

Added: Q-C3 asks for the respondent's ESTIMATE of time savings. VIG_P6 asks about the respondent's REACTION to hearing the dose percentage. Different questions even though both involve time savings.

---

*Template for future entries:*

## v1.X — Post-Run N (YYYY-MM-DD)

**Transcript analyzed:** [filename]  
**Agreement (Run N, schema v1.X-1):** XX.X% (X correct, X incorrect, X missed)  
**Key finding:** [one-sentence summary]

**Schema snapshot:** `config/snapshots/schema_v1.X.json`

### Changes
1. [Target] — [What changed and why]
