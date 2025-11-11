import { useCallback, useEffect, useMemo, useState } from "react";
import { app as teamsApp } from "@microsoft/teams-js";
import {
  InteractionRequiredAuthError,
  InteractionStatus,
} from "@azure/msal-browser";
import { useMsal } from "@azure/msal-react";
import "./App.css";
import { loginRequest } from "./authConfig";

type HostEnvironment = "web" | "teamsWeb" | "teamsDesktop" | "unknown";

interface GraphUser {
  displayName?: string;
  givenName?: string;
  surname?: string;
  jobTitle?: string;
  mail?: string;
  userPrincipalName?: string;
  mobilePhone?: string;
  businessPhones?: string[];
  officeLocation?: string;
  id?: string;
  preferredLanguage?: string;
}

const GRAPH_ME_ENDPOINT =
  "https://graph.microsoft.com/v1.0/me?$select=id,displayName,givenName,surname,jobTitle,mail,userPrincipalName,mobilePhone,businessPhones,officeLocation,preferredLanguage";

function App() {
  const { instance, accounts, inProgress } = useMsal();
  const [environment, setEnvironment] = useState<HostEnvironment>("unknown");
  const [initializingEnvironment, setInitializingEnvironment] = useState(true);
  const [userProfile, setUserProfile] = useState<GraphUser | null>(null);
  const [loadingProfile, setLoadingProfile] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [autoLoginTriggered, setAutoLoginTriggered] = useState(false);

  const activeAccount = useMemo(() => {
    return instance.getActiveAccount() ?? accounts[0] ?? null;
  }, [instance, accounts]);

  useEffect(() => {
    const detectEnvironment = async () => {
      try {
        await teamsApp.initialize();
        const context = await teamsApp.getContext();
        const hostInfo =
          (context as any)?.app?.host ??
          (context as any)?.host ??
          (context as any)?.hostInfo;
        const clientType =
          hostInfo?.clientType ?? (context as any)?.hostClientType;
        switch (clientType) {
          case "desktop":
            setEnvironment("teamsDesktop");
            break;
          case "web":
            setEnvironment("teamsWeb");
            break;
          default:
            setEnvironment("teamsWeb");
            break;
        }
      } catch {
        setEnvironment("web");
      } finally {
        setInitializingEnvironment(false);
      }
    };

    detectEnvironment();
  }, []);

  const fetchGraphProfile = useCallback(async () => {
    if (!activeAccount) {
      return;
    }
    setLoadingProfile(true);
    setErrorMessage(null);

    try {
      const { accessToken } = await instance.acquireTokenSilent({
        ...loginRequest,
        account: activeAccount,
      });
      const response = await fetch(GRAPH_ME_ENDPOINT, {
        headers: {
          Authorization: `Bearer ${accessToken}`,
        },
      });

      if (!response.ok) {
        throw new Error(
          `Graph API 回應異常 (${response.status} ${response.statusText})`,
        );
      }

      const profile = (await response.json()) as GraphUser;
      setUserProfile(profile);
    } catch (error) {
      if (error instanceof InteractionRequiredAuthError) {
        setUserProfile(null);
      } else if (error instanceof Error) {
        setErrorMessage(error.message);
        setUserProfile(null);
      } else {
        setErrorMessage("未知錯誤，請稍後再試。");
        setUserProfile(null);
      }
    } finally {
      setLoadingProfile(false);
    }
  }, [activeAccount, instance]);

  useEffect(() => {
    if (
      activeAccount &&
      inProgress === InteractionStatus.None &&
      !userProfile &&
      !loadingProfile
    ) {
      fetchGraphProfile();
    }
  }, [
    activeAccount,
    fetchGraphProfile,
    inProgress,
    loadingProfile,
    userProfile,
  ]);

  const handleLogin = useCallback(async () => {
    setErrorMessage(null);
    try {
      await instance.loginRedirect({
        ...loginRequest,
        redirectUri:
          import.meta.env.VITE_AAD_REDIRECT_URI ?? window.location.href,
      });
    } catch (error) {
      if (error instanceof Error) {
        setErrorMessage(error.message);
      } else {
        setErrorMessage("登入時發生未知錯誤。");
      }
    }
  }, [instance]);

  const handleLogout = useCallback(async () => {
    setErrorMessage(null);
    try {
      await instance.logoutRedirect({
        account: activeAccount ?? undefined,
      });
    } catch (error) {
      if (error instanceof Error) {
        setErrorMessage(error.message);
      } else {
        setErrorMessage("登出時發生未知錯誤。");
      }
    }
  }, [activeAccount, instance]);

  useEffect(() => {
    if (
      environment === "teamsDesktop" &&
      !initializingEnvironment &&
      !activeAccount &&
      !autoLoginTriggered &&
      inProgress === InteractionStatus.None
    ) {
      setAutoLoginTriggered(true);
      void handleLogin();
    }
  }, [
    activeAccount,
    autoLoginTriggered,
    environment,
    handleLogin,
    inProgress,
    initializingEnvironment,
  ]);

  const renderEnvironmentLabel = () => {
    switch (environment) {
      case "web":
        return "瀏覽器直連";
      case "teamsWeb":
        return "Teams（瀏覽器版）";
      case "teamsDesktop":
        return "Teams（桌面版）";
      default:
        return "環境偵測中…";
    }
  };

  const renderProfile = () => {
    if (loadingProfile) {
      return <p className="status-text">載入個人資訊中…</p>;
    }

    if (userProfile) {
      return (
        <div className="profile-card">
          <h2>登入資訊</h2>
          <dl>
            <div>
              <dt>顯示名稱</dt>
              <dd>{userProfile.displayName ?? "—"}</dd>
            </div>
            <div>
              <dt>主要帳號</dt>
              <dd>{userProfile.userPrincipalName ?? "—"}</dd>
            </div>
            <div>
              <dt>電子郵件</dt>
              <dd>{userProfile.mail ?? userProfile.userPrincipalName ?? "—"}</dd>
            </div>
            <div>
              <dt>職稱</dt>
              <dd>{userProfile.jobTitle ?? "—"}</dd>
            </div>
            <div>
              <dt>手機</dt>
              <dd>{userProfile.mobilePhone ?? "—"}</dd>
            </div>
            <div>
              <dt>辦公室電話</dt>
              <dd>
                {userProfile.businessPhones?.length
                  ? userProfile.businessPhones.join(" / ")
                  : "—"}
              </dd>
            </div>
            <div>
              <dt>辦公地點</dt>
              <dd>{userProfile.officeLocation ?? "—"}</dd>
            </div>
            <div>
              <dt>偏好語言</dt>
              <dd>{userProfile.preferredLanguage ?? "—"}</dd>
            </div>
            <div>
              <dt>物件 ID</dt>
              <dd>{userProfile.id ?? "—"}</dd>
            </div>
          </dl>
        </div>
      );
    }

    return (
      <p className="status-text">
        尚未取得使用者資訊，請先完成登入流程。
      </p>
    );
  };

  const shouldShowLoginButton =
    environment !== "teamsDesktop" && !activeAccount;

  return (
    <div className="container">
      <header>
        <h1>Rhema Teams 中控面板</h1>
        <p className="env-label">偵測環境：{renderEnvironmentLabel()}</p>
      </header>

      {shouldShowLoginButton && (
        <button
          className="primary-button"
          onClick={() => {
            void handleLogin();
          }}
          disabled={inProgress !== InteractionStatus.None}
        >
          {inProgress === InteractionStatus.Login
            ? "登入中…"
            : "使用 Microsoft 登入"}
        </button>
      )}

      {activeAccount && (
        <div className="actions">
          <span className="account-chip">
            {activeAccount.username ?? activeAccount.homeAccountId}
          </span>
          <button
            className="secondary-button"
            onClick={() => {
              void handleLogout();
            }}
            disabled={inProgress !== InteractionStatus.None}
          >
            登出
          </button>
        </div>
      )}

      {errorMessage && <p className="error-text">{errorMessage}</p>}

      <section className="content">{renderProfile()}</section>
    </div>
  );
}

export default App;
