#include "presence_provider_factory.h"
#include "stub_presence_provider.h"

namespace OutlookIMPlugin {

PresenceProviderFactory& PresenceProviderFactory::Instance() {
    static PresenceProviderFactory instance;
    return instance;
}

void PresenceProviderFactory::SetProvider(std::shared_ptr<IIMPresenceProvider> provider) {
    std::lock_guard<std::mutex> lock(mutex_);
    provider_ = std::move(provider);
}

std::shared_ptr<IIMPresenceProvider> PresenceProviderFactory::GetProvider() {
    std::lock_guard<std::mutex> lock(mutex_);
    if (!provider_) {
        provider_ = std::make_shared<StubPresenceProvider>();
    }
    return provider_;
}

} // namespace OutlookIMPlugin
