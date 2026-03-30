#pragma once
// IIMPresenceProvider — abstract interface for IM client communication layer.
// Concrete implementations (Named Pipes, WebSocket, etc.) are injected at runtime.
// StubPresenceProvider is the built-in default for development and testing.

#include "presence_data.h"
#include <functional>
#include <string>
#include <vector>

namespace OutlookIMPlugin {

class IIMPresenceProvider {
public:
    virtual ~IIMPresenceProvider() = default;

    // Connection management
    virtual bool Connect() = 0;
    virtual void Disconnect() = 0;
    virtual bool IsConnected() const = 0;

    // Presence queries
    virtual PresenceData QueryPresence(const std::wstring& sipUri) = 0;
    virtual std::vector<PresenceData> BatchQueryPresence(const std::vector<std::wstring>& sipUris) = 0;

    // Subscription management
    virtual void Subscribe(const std::vector<std::wstring>& sipUris) = 0;
    virtual void Unsubscribe(const std::vector<std::wstring>& sipUris) = 0;

    // Conversation
    virtual bool StartConversation(int modality, const std::vector<std::wstring>& sipUris) = 0;

    // Group queries
    virtual std::vector<GroupData> QueryGroups() = 0;

    // Callback types
    using PresenceUpdateCallback = std::function<void(const std::wstring& sipUri, const PresenceData& data)>;
    using ConnectionStateCallback = std::function<void(bool connected)>;

    // Callback registration
    virtual void SetPresenceUpdateCallback(PresenceUpdateCallback callback) = 0;
    virtual void SetConnectionStateCallback(ConnectionStateCallback callback) = 0;
};

} // namespace OutlookIMPlugin
