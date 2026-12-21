import { StoreProvider, useStore } from './state/store';
import Header from './ui/Header';
import ChatView from './ui/ChatView';
import SettingsView from './ui/views/SettingsView';
import DiagnosticsView from './ui/views/DiagnosticsView';

function Shell() {
  const { view } = useStore();
  return (
    <div className="flex h-full flex-col">
      <Header />
      {view === 'chat' && <ChatView />}
      {view === 'settings' && <SettingsView />}
      {view === 'diagnostics' && <DiagnosticsView />}
    </div>
  );
}

export default function App() {
  return (
    <StoreProvider>
      <Shell />
    </StoreProvider>
  );
}
