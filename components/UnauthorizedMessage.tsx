import { SignInButton } from "./SignInButton";

export default function UnauthorizedMessage() {
  return (
    <section className="panel welcome-panel" aria-labelledby="sign-in-title">
      <span className="eyebrow">Microsoft identity · App Router</span>
      <h1 id="sign-in-title">Authentication starts here.</h1>
      <p className="lede">
        Sign in to explore account details, app roles, and access-token acquisition
        in this Next.js sample.
      </p>
      <SignInButton />
      <p className="caption">You will continue to Microsoft to sign in securely.</p>
    </section>
  );
}
