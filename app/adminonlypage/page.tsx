import Link from "next/link";
import UserRolesContainer from "@/components/UserRolesContainer";
import { ADMIN_ROLE } from "@/msal/authConfig";

export default function AdminOnlyPage() {
  return (
    <>
      <Link href="/" className="back-link">← Back to examples</Link>
      <section className="page-heading">
        <span className="eyebrow">Example 01 · App roles</span>
        <h1>A page for the right role.</h1>
        <p className="lede">This sample checks the app roles in your signed-in account.</p>
      </section>
      <UserRolesContainer
        allowedRoles={[ADMIN_ROLE]}
        fallback={
          <section className="panel access-panel" aria-labelledby="access-denied-title">
            <span className="status-badge status-neutral">Role required</span>
            <h2 id="access-denied-title">This account does not have access.</h2>
            <p>Assign the sample admin app role to this account in Microsoft Entra ID, then sign in again to refresh your roles.</p>
          </section>
        }
      >
        <section className="panel access-panel" aria-labelledby="access-granted-title">
          <span className="status-badge status-success">Role confirmed</span>
          <h2 id="access-granted-title">Welcome to the admin example.</h2>
          <p>Your account has the expected app role, so this part of the interface is visible.</p>
        </section>
      </UserRolesContainer>
      <p className="security-note">
        This is a presentation example. Protected data belongs behind an API that validates the access token and checks authorization on every request.
      </p>
    </>
  );
}
