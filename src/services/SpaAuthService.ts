import * as msal from "@azure/msal-browser";

export default class SpaAuthService {

    private static clientId: string = "6f78c513-0e8e-46a8-a327-d77fe4f4bc41";
    private static authority: string = "https://login.microsoftonline.com/656793e6-d51d-4bb2-b5fa-c66ddd181a40";

    private static scopesPowerBi : string[] = [
            
            "https://analysis.windows.net/powerbi/api/Report.Read.All"    
    ];

    private static msalConfig: msal.Configuration = {
        auth: {
            clientId: SpaAuthService.clientId,
            authority: SpaAuthService.authority,  
            redirectUri: "this.props.redirectUri"          
        },
        cache: {
            cacheLocation: "localStorage",
            storeAuthStateInCookie: true
        }
    };

    private static publicApplication: msal.PublicClientApplication =
        new msal.PublicClientApplication(SpaAuthService.msalConfig);

  

    static async getAccessToken(userName): Promise<string> {
      
        var tokenRequest: msal.SilentRequest = {
            scopes: SpaAuthService.scopesPowerBi,
            account: SpaAuthService.publicApplication.getAccountByUsername(userName)
        };

        var tokenReponse: msal.AuthenticationResult;
        try {
            tokenReponse = <msal.AuthenticationResult>(await SpaAuthService.publicApplication.acquireTokenSilent(tokenRequest));
        }
        catch (error) {
            if (error instanceof msal.InteractionRequiredAuthError) {
                tokenReponse = await SpaAuthService.publicApplication.acquireTokenPopup(tokenRequest); 
            }
            else { 
                throw error;
            }
        }
        // return access token to caller 
        var accessToken: string = tokenReponse.accessToken;
        return accessToken;    
    }

}
