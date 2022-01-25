import { ApplicationInsights } from '@microsoft/applicationinsights-web';
import { ReactPlugin, withAITracking } from '@microsoft/applicationinsights-react-js';
import { globalHistory } from "@reach/router";
 
//let appInsightsKey : string = "8b5ac6d9-20d1-46e3-a581-fec04db35bc9";
const reactPlugin = new ReactPlugin();
const ai = new ApplicationInsights({
    config: {
        instrumentationKey: AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV,
        extensions: [reactPlugin],
        extensionConfig: {
            [reactPlugin.identifier]: { history: globalHistory }
        }
    }
});
ai.loadAppInsights();
 
export default (Component) => withAITracking(reactPlugin, Component);
export const appInsights = ai.appInsights;
