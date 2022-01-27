import { ApplicationInsights } from '@microsoft/applicationinsights-web';
import { ReactPlugin, withAITracking } from '@microsoft/applicationinsights-react-js';
import { globalHistory } from "@reach/router";
 
let appInsightsKey : string = AZURE_APPINSIGHTS_INSTRUMENTATIONKEY_ENVV;
console.log("Instrument key : "+appInsightsKey);
const reactPlugin = new ReactPlugin();
const ai = new ApplicationInsights({
    config: {
        instrumentationKey: appInsightsKey,
        extensions: [reactPlugin],
        extensionConfig: {
            [reactPlugin.identifier]: { history: globalHistory }
        }
    }
});
ai.loadAppInsights();
 
export default (Component) => withAITracking(reactPlugin, Component);
export const appInsights = ai.appInsights;
