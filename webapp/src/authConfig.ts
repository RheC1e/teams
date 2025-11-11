export const msalConfig = {
  auth: {
    clientId: import.meta.env.VITE_AAD_CLIENT_ID ?? "",
    authority:
      import.meta.env.VITE_AAD_AUTHORITY ??
      `https://login.microsoftonline.com/${import.meta.env.VITE_AAD_TENANT_ID ?? "common"}`,
    redirectUri:
      import.meta.env.VITE_AAD_REDIRECT_URI ?? window.location.origin,
    navigateToLoginRequestUrl: true,
  },
  cache: {
    cacheLocation: "sessionStorage",
    storeAuthStateInCookie: true,
  },
};

export const loginRequest = {
  scopes: [
    "User.Read",
    "User.ReadBasic.All",
    "email",
    "GroupMember.Read.All",
    "profile",
  ],
};

