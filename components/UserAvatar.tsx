"use client";

import { useAccount } from "@azure/msal-react";
import Image from "next/image";
import { useEffect, useState } from "react";
import { getUserPhotoAvatar } from "@/msal/msalGraph";
import { extractInitials } from "@/msal/userHelper";

interface UserAvatarProps {
  showInfo?: boolean;
}

interface AccountPhoto {
  accountId: string;
  url: string;
}

export default function UserAvatar({ showInfo = false }: UserAvatarProps) {
  const account = useAccount();
  const [photo, setPhoto] = useState<AccountPhoto | null>(null);
  const [failedPhotoUrl, setFailedPhotoUrl] = useState<string | null>(null);

  useEffect(() => {
    if (!account) return;

    const controller = new AbortController();
    let disposed = false;
    let ownedUrl: string | null = null;

    getUserPhotoAvatar(account, controller.signal)
      .then((url) => {
        if (disposed) {
          if (url) URL.revokeObjectURL(url);
          return;
        }

        ownedUrl = url;
        setPhoto(url ? { accountId: account.homeAccountId, url } : null);
      })
      .catch(() => {
        if (!disposed) setPhoto(null);
      });

    return () => {
      disposed = true;
      controller.abort();
      if (ownedUrl) URL.revokeObjectURL(ownedUrl);
    };
  }, [account]);

  const photoUrl = photo?.accountId === account?.homeAccountId ? photo?.url : null;
  const initials = extractInitials(account?.name) || "?";

  return (
    <div className="account-profile">
      <div className="avatar" aria-hidden="true">
        {photoUrl && photoUrl !== failedPhotoUrl ? (
          <Image
            alt=""
            src={photoUrl}
            width={44}
            height={44}
            unoptimized
            onError={() => setFailedPhotoUrl(photoUrl)}
          />
        ) : initials}
      </div>
      {showInfo ? (
        <div className="account-details">
          <span className="account-name">{account?.name || "Microsoft account"}</span>
          {account?.username ? <span className="account-email">{account.username}</span> : null}
        </div>
      ) : <span className="sr-only">Account profile</span>}
    </div>
  );
}
