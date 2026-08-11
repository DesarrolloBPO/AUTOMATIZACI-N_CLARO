import { PublicClientApplication } from '@azure/msal-browser'

export const msalConfig = {
  auth: {
    clientId: '4af791ab-bbab-4cbb-b59d-054d945a675b',
    authority: 'https://login.microsoftonline.com/61c0cc10-ebc1-40fb-b32f-def1c66a403c',
    redirectUri: 'http://localhost:5173/',
  },
  cache: {
    cacheLocation: 'sessionStorage',
    storeAuthStateInCookie: false,
  },
}

export const loginRequest = {
  scopes: ['User.Read'],
}

export const msalInstance = new PublicClientApplication(msalConfig)
