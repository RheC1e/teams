import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { PublicClientApplication, EventType } from "@azure/msal-browser";
import { MsalProvider } from "@azure/msal-react";
import "./index.css";
import App from "./App.tsx";
import { msalConfig } from "./authConfig";

const msalInstance = new PublicClientApplication(msalConfig);

msalInstance.addEventCallback((event) => {
  if (event.eventType === EventType.LOGIN_SUCCESS && event.payload) {
    const account = (event.payload as any).account;
    if (account) {
      msalInstance.setActiveAccount(account);
    }
  }
});

Promise.resolve(msalInstance.initialize())
  .then(() => msalInstance.handleRedirectPromise())
  .finally(() => {
    const activeAccount = msalInstance.getActiveAccount();
    if (!activeAccount) {
      const [firstAccount] = msalInstance.getAllAccounts();
      if (firstAccount) {
        msalInstance.setActiveAccount(firstAccount);
      }
    }

    createRoot(document.getElementById("root")!).render(
      <StrictMode>
        <MsalProvider instance={msalInstance}>
          <App />
        </MsalProvider>
      </StrictMode>,
    );
  });
