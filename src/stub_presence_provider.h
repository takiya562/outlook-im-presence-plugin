#pragma once
// StubPresenceProvider — built-in default IIMPresenceProvider implementation.
// Returns offline status for all queries. Used for development and testing.

#include "iim_presence_provider.h"

namespace OutlookIMPlugin {

class StubPresenceProvider : public IIMPresenceProvider {
public:
    StubPresenceProvider() = default;
    ~StubPresenceProvider() override = default;

    bool Connect() override;
    void Disconnect() override;
    bool IsConnected() const override;

    PresenceData QueryPresence(const std::wstring& sipUri) override;
    std::vector<PresenceData> BatchQueryPresence(const std::vector<std::wstring>& sipUris) override;

    void Subscribe(const std::vector<std::wstring>& sipUris) override;
    void Unsubscribe(const std::vector<std::wstring>& sipUris) override;

    bool StartConversation(int modality, const std::vector<std::wstring>& sipUris) override;

    std::vector<GroupData> QueryGroups() override;

    void SetPresenceUpdateCallback(PresenceUpdateCallback callback) override;
    void SetConnectionStateCallback(ConnectionStateCallback callback) override;

private:
    bool connected_ = false;
    PresenceUpdateCallback presenceCallback_;
    ConnectionStateCallback connectionCallback_;
};

} // namespace OutlookIMPlugin
