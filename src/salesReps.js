// Sales reps from the OMD roster. The add-in matches the recipient email to this list.
// Addresses are the full mailbox addresses for the names on that roster.
const ROSTER = [
  ["colby@tombari.net", "Colby Litzenberger"],
  ["grant@odonnellmetaldeck.com", "Grant S"],
  ["seth@odonnellmetaldeck.com", "Seth R"],
  ["cj@tombari.net", "CJ Shoquist"],
  ["alejandro@odonnellmetaldeck.com", "Alejandro"],
  ["abraham@odonnellmetaldeck.com", "Abraham Saulten"],
  ["bsnyder@metaldeckdirect.com", "Bill Snyder"],
  ["jmumma@metaldeckdirect.com", "Jonathan M"],
  ["mike.tombari@odonnellmetaldeck.com", "Mike Tombari"],
  ["pamela@odonnellmetaldeck.com", "Pam Knapp"],
  ["josh@tombari.net", "Josh Comfort"],
  ["david.s@odonnellmetaldeck.com", "David Shuldiner"],
  ["stephen@odonnellmetaldeck.com", "Stephen G"],
  ["jarret@odonnellmetaldeck.com", "Jarret L"],
  ["matt.stephens@odonnellmetaldeck.com", "Matt Stephens"],
  ["mikeb@odonnellmetaldeck.com", "Mike Barnes"],
  ["allenk@odonnellmetaldeck.com", "Allen K"],
  ["mattg@odonnellmetaldeck.com", "Matt Glick"],
  ["todd@odonnellmetaldeck.com", "Todd Newton"],
  ["bobby@odonnellmetaldeck.com", "Bobby R"],
  ["andrew@odonnellmetaldeck.com", "Andrew M"],
  ["matt@odonnellmetaldeck.com", "Matt Weiss"],
];

const BY_EMAIL = new Map(ROSTER.map(([email, name]) => [email, name]));

/** Roster name for a recipient email, or null when that address is not a sales rep. */
export function salesRepFromRecipient(email) {
  const addr = String(email || "").trim().toLowerCase();
  const name = BY_EMAIL.get(addr);
  return name ? { name, email: addr, how: "Recipient email" } : null;
}
