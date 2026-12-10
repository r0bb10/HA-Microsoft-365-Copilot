# Microsoft 365 Copilot for Home Assistant

This custom integration links Microsoft 365 Copilot directly to Home Assistant Assist. OAuth, token refresh, model verification, and chat all run inside Home Assistant. The integration uses Microsoft's private Copilot web backend, so Microsoft or tenant changes can affect availability.

References: [opencode-m365-copilot](https://github.com/chrischall/opencode-copilot-plugin) for the chat protocol and [M365Bridge](https://github.com/KilimcininKorOglu/M365Bridge/blob/main/pkg/setup/login.go) for device sign-in.
