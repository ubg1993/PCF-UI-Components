import { IInputs, IOutputs } from "./generated/ManifestTypes";
import * as msal from "@azure/msal-browser";

const CLIENT_ID = "ed70c4a9-d194-41ed-bf8c-76702927131b"; // e.g. ed70c4a9-...
const TENANT_ID = "dafee627-3f02-436a-b014-2dfa798497df"; // e.g. dafee627-...
const ORG_URL = "https://orge5e762bd.crm16.dynamics.com"; // e.g. https://orge5e762bd.crm16.dynamics.com

// Determine redirect URI based on environment
const redirectUri = window.location.origin.includes("localhost")
  ? "http://localhost:8181" // local test harness
  : ORG_URL;                 // production Dynamics page

// MSAL config
const msalConfig: msal.Configuration = {
  auth: {
    clientId: CLIENT_ID,
    authority: `https://login.microsoftonline.com/${TENANT_ID}`,
    redirectUri: redirectUri
  }
};

export class AccountCreator implements ComponentFramework.StandardControl<IInputs, IOutputs> {
  private _container: HTMLDivElement;
  private _input: HTMLInputElement;
  private _btn: HTMLButtonElement;
  private _status: HTMLDivElement;
  private _msalInstance: msal.PublicClientApplication;

  constructor() {
    this._msalInstance = new msal.PublicClientApplication(msalConfig);
  }

  public init(
    context: ComponentFramework.Context<IInputs>,
    notifyOutputChanged: () => void,
    state: ComponentFramework.Dictionary,
    container: HTMLDivElement
  ): void {
    this._container = container;
    container.innerHTML = "";

    const wrapper = document.createElement("div");
    wrapper.style.maxWidth = "400px";
    wrapper.style.padding = "8px";
    wrapper.style.fontFamily = "Segoe UI, Arial, sans-serif";

    this._input = document.createElement("input");
    this._input.type = "text";
    this._input.placeholder = "Account Name";
    this._input.style.width = "100%";
    this._input.style.padding = "8px";
    this._input.style.marginBottom = "8px";

    this._btn = document.createElement("button");
    this._btn.innerText = "Create Account in Dynamics";
    this._btn.style.padding = "8px 12px";
    this._btn.onclick = () => this.onCreateClicked();

    this._status = document.createElement("div");
    this._status.style.marginTop = "10px";
    this._status.style.minHeight = "24px";

    wrapper.appendChild(this._input);
    wrapper.appendChild(this._btn);
    wrapper.appendChild(this._status);

    container.appendChild(wrapper);
  }

  public async onCreateClicked() {
    const accountName = this._input.value && this._input.value.trim();
    if (!accountName) {
      this._status.innerText = "Please enter an Account Name.";
      return;
    }

    try {
      this._status.innerText = "Initializing MSAL / signing in...";

      // Initialize MSAL (required for @azure/msal-browser v2+)
      await this._msalInstance.initialize();

      // Login popup for basic scopes
      const loginResponse = await this._msalInstance.loginPopup({
        scopes: ["openid", "profile"]
      });

      // Acquire token for Dynamics
      const tokenRequest = {
        scopes: [`${ORG_URL}/user_impersonation`],
        account: loginResponse.account
      };

      const tokenResponse = await this._msalInstance.acquireTokenSilent(tokenRequest).catch(async (err) => {
        // fallback to interactive if silent fails
        return await this._msalInstance.acquireTokenPopup(tokenRequest);
      });

      const accessToken = tokenResponse.accessToken;
      if (!accessToken) throw new Error("No access token obtained.");

      this._status.innerText = "Creating account in Dynamics...";

      const url = `${ORG_URL}/api/data/v9.2/accounts`;
      const body = { name: accountName };

      const createResp = await fetch(url, {
        method: "POST",
        headers: {
          "Authorization": `Bearer ${accessToken}`,
          "Content-Type": "application/json",
          "OData-MaxVersion": "4.0",
          "OData-Version": "4.0",
          "Accept": "application/json"
        },
        body: JSON.stringify(body)
      });

      if (!createResp.ok) {
        const text = await createResp.text();
        throw new Error(`Dynamics API error: ${createResp.status} ${text}`);
      }

      const loc = createResp.headers.get("OData-EntityId") || createResp.headers.get("Location");
      this._status.innerText = `Account created successfully. ${loc ? "Entity: " + loc : ""}`;
    } catch (err: unknown) {
      console.error(err);
      let message = "Unknown error";
      if (err instanceof Error) message = err.message;
      else if (typeof err === "string") message = err;
      else message = JSON.stringify(err);
      this._status.innerText = `Error: ${message}`;
    }
  }

  public updateView(context: ComponentFramework.Context<IInputs>): void {
    // optional
  }

  public getOutputs(): IOutputs {
    return {};
  }

  public destroy(): void {
    // cleanup if needed
  }
}
