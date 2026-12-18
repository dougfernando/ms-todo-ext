import { getPreferenceValues, OAuth } from "@raycast/api"
import fetch from "node-fetch"

interface Preferences {
    clientId: string
}

const scope = "Tasks.ReadWrite offline_access"

export const oauthClient = new OAuth.PKCEClient({
    redirectMethod: OAuth.RedirectMethod.Web,
    providerName: "Microsoft",
    providerId: "microsoft",
    providerIcon: "microsoft.png",
    description: "Connect your Microsoft account to get started.",
})

// Only allow one sign-in flow at a time: several commands/effects calling
// authorize() at once would race and redeem the same one-time code twice.
let authorizeInFlight: Promise<void> | null = null

export function authorize(): Promise<void> {
    if (!authorizeInFlight) {
        authorizeInFlight = doAuthorize().finally(() => {
            authorizeInFlight = null
        })
    }
    return authorizeInFlight
}

async function doAuthorize(): Promise<void> {
    const { clientId } = getPreferenceValues<Preferences>()
    const tokenSet = await oauthClient.getTokens()
    if (tokenSet?.accessToken) {
        if (tokenSet.refreshToken && tokenSet.isExpired()) {
            const newTokens = await refreshTokens(tokenSet.refreshToken)
            await oauthClient.setTokens(newTokens)
        }
        return
    }

    const authRequest = await oauthClient.authorizationRequest({
        endpoint: "https://login.microsoftonline.com/common/oauth2/v2.0/authorize",
        clientId,
        scope,
    })
    console.log("Auth Request before authorize:", JSON.stringify(authRequest))
    const { authorizationCode } = await oauthClient.authorize(authRequest)
    console.log("Auth Request after authorize:", JSON.stringify(authRequest))
    const newTokens = await fetchTokens(authRequest, authorizationCode)
    await oauthClient.setTokens(newTokens)
}

async function fetchTokens(authRequest: OAuth.AuthorizationRequest, authCode: string): Promise<OAuth.TokenResponse> {
    console.log("Auth Request in fetchTokens:", JSON.stringify(authRequest))
    const { clientId } = getPreferenceValues<Preferences>()
    const response = await fetch("https://login.microsoftonline.com/common/oauth2/v2.0/token", {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({
            client_id: clientId,
            code: authCode,
            redirect_uri: authRequest.redirectURI,
            code_verifier: authRequest.codeVerifier,
            grant_type: "authorization_code",
        }),
    })

    if (!response.ok) {
        const error = await response.text()
        throw new Error(error)
    }

    return (await response.json()) as OAuth.TokenResponse
}

async function refreshTokens(refreshToken: string): Promise<OAuth.TokenResponse> {
    const { clientId } = getPreferenceValues<Preferences>()
    const response = await fetch("https://login.microsoftonline.com/common/oauth2/v2.0/token", {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({
            client_id: clientId,
            refresh_token: refreshToken,
            grant_type: "refresh_token",
            scope,
        }),
    })

    if (!response.ok) {
        await oauthClient.removeTokens()
        throw new Error("Failed to refresh tokens")
    }

    const tokenResponse = (await response.json()) as OAuth.TokenResponse
    tokenResponse.refresh_token = tokenResponse.refresh_token ?? refreshToken
    return tokenResponse
}

export async function getAccessToken(): Promise<string> {
    const tokenSet = await oauthClient.getTokens()
    if (!tokenSet?.accessToken) {
        throw new Error("Not authenticated")
    }
    if (tokenSet.refreshToken && tokenSet.isExpired()) {
        const newTokens = await refreshTokens(tokenSet.refreshToken)
        await oauthClient.setTokens(newTokens)
        return newTokens.access_token
    }
    return tokenSet.accessToken
}

// Microsoft Graph returns long collections in pages (linked by @odata.nextLink).
// Follow every page so all lists / tasks come back, not just the first batch.
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export async function collectAllPages(firstPage: any, token: string): Promise<any[]> {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const items: any[] = [...(firstPage?.value ?? [])]
    let next: string | undefined = firstPage?.["@odata.nextLink"]
    while (next) {
        let response = await fetch(next, { headers: { Authorization: `Bearer ${token}` } })
        if (response.status === 429) {
            const wait = parseInt(response.headers.get("Retry-After") || "5", 10)
            await new Promise((r) => setTimeout(r, wait * 1000))
            response = await fetch(next, { headers: { Authorization: `Bearer ${token}` } })
        }
        if (!response.ok) {
            throw new Error(`Failed to fetch next page (HTTP ${response.status})`)
        }
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const page: any = await response.json()
        items.push(...(page.value ?? []))
        next = page["@odata.nextLink"]
    }
    return items
}

// Fetch every To Do list. The plain /me/todo/lists endpoint can silently stop
// early for accounts with many lists, so use the delta feed, which pages
// through all of them (following @odata.nextLink until the deltaLink).
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export async function fetchAllTaskLists(): Promise<any[]> {
    const token = await getAccessToken()
    const response = await fetch("https://graph.microsoft.com/v1.0/me/todo/lists/delta", {
        headers: { Authorization: `Bearer ${token}` },
    })
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const data: any = await response.json()
    if (!response.ok || data.error) {
        throw new Error(data.error?.message || `Failed to fetch task lists (HTTP ${response.status})`)
    }
    const items = await collectAllPages(data, token)
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const byId = new Map<string, any>()
    for (const list of items) {
        if (list["@removed"] || !list.displayName) continue
        byId.set(list.id, list)
    }
    return [...byId.values()].sort((a, b) => {
        if (a.wellknownListName === "defaultList") return -1
        if (b.wellknownListName === "defaultList") return 1
        return a.displayName.localeCompare(b.displayName, undefined, { sensitivity: "base" })
    })
}
