// Shared by sign-in, sign-out, and explicit token consent. Silent requests do not
// open UI. Prevent concurrent callers from starting competing interactions.
let interactionInProgress = false;

export async function runInteractive<T>(action: () => Promise<T>): Promise<T> {
  if (interactionInProgress) throw new Error("An authentication interaction is already in progress.");
  interactionInProgress = true;
  try {
    return await action();
  } finally {
    interactionInProgress = false;
  }
}
