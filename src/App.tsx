import { StoreProvider, useStore } from './state/store';
import Header from './ui/Header';
import ChatView from './ui/ChatView';
import SettingsView from './ui/views/SettingsView';
import DiagnosticsView from './ui/views/DiagnosticsView';
import CharterView from './ui/views/CharterView';
import HistoryView from './ui/views/HistoryView';
import AdminView from './ui/views/AdminView';

function Shell() {
  const { view } = useStore();
  return (
    <div className="flex h-full flex-col">
      <Header />
      {view === 'chat' && <ChatView />}
      {view === 'settings' && <SettingsView />}
      {view === 'diagnostics' && <DiagnosticsView />}
      {view === 'charter' && <CharterView />}
      {view === 'history' && <HistoryView />}
      {view === 'admin' && <AdminView />}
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
