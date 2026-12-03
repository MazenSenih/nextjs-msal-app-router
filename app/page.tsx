import Link from "next/link";
import UserRolesContainer from "@/components/UserRolesContainer";
import { ADMIN_ROLE } from "@/msal/authConfig";

export default function Home() {
  return (
    <>
      <section className="page-heading">
        <span className="eyebrow">Your session is ready</span>
        <h1>Signed in. Ready to explore.</h1>
        <p className="lede">Two small examples to help you connect Microsoft identity to your application.</p>
      </section>
      <div className="example-grid">
        <Link href="/adminonlypage" className="example-card">
          <span className="card-number" aria-hidden="true">01</span>
          <h2>App roles</h2>
          <p>Show a page based on the roles assigned to your account.</p>
          <span className="card-link">Explore role access <span aria-hidden="true">→</span></span>
        </Link>
        <Link href="/gettokentest" className="example-card">
          <span className="card-number" aria-hidden="true">02</span>
          <h2>Access tokens</h2>
          <p>Request a token for your API and check whether consent is needed.</p>
          <span className="card-link">Test token acquisition <span aria-hidden="true">→</span></span>
        </Link>
      </div>
      <section className="panel role-summary" aria-labelledby="role-status-title">
        <h2 id="role-status-title">Your role access</h2>
        <UserRolesContainer
          allowedRoles={[ADMIN_ROLE]}
          fallback={<p className="muted">The sample admin role is not assigned to this account.</p>}
        >
          <p className="success-message">Your account has the sample admin role.</p>
        </UserRolesContainer>
        <p className="caption">Role checks here control the interface. Your API must validate tokens and enforce access independently.</p>
      </section>
    </>
  );
}
