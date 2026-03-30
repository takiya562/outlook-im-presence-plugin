#pragma once
// PresenceProviderFactory — singleton that manages the active IIMPresenceProvider.
// External implementations are injected via SetProvider(). If none is set,
// GetProvider() returns a StubPresenceProvider instance.

#include "iim_presence_provider.h"
#include <mutex>
#include <memory>

namespace OutlookIMPlugin {

class PresenceProviderFactory {
public:
    // Non-copyable, non-movable
    PresenceProviderFactory(const PresenceProviderFactory&) = delete;
    PresenceProviderFactory& operator=(const PresenceProviderFactory&) = delete;

    /// Returns the singleton instance.
    static PresenceProviderFactory& Instance();

    /// Inject an external IIMPresenceProvider implementation.
    void SetProvider(std::shared_ptr<IIMPresenceProvider> provider);

    /// Returns the current provider. Falls back to StubPresenceProvider if
    /// no external implementation has been injected.
    std::shared_ptr<IIMPresenceProvider> GetProvider();

private:
    PresenceProviderFactory() = default;

    std::mutex mutex_;
    std::shared_ptr<IIMPresenceProvider> provider_;
};

} // namespace OutlookIMPlugin
