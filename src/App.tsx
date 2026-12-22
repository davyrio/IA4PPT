import { StoreProvider, useStore } from './state/store';
import Header from './ui/Header';
import ChatView from './ui/ChatView';
import SettingsView from './ui/views/SettingsView';
import DiagnosticsView from './ui/views/DiagnosticsView';
import CharterView from './ui/views/CharterView';
import HistoryView from './ui/views/HistoryView';
import AdminApp from './admin/ui/AdminApp';

function Shell() {
  const { view } = useStore();
  // Administration : application plein écran, sans l'en-tête du volet
  if (view === 'admin') return <AdminApp />;
  return (
    <div className="flex h-full flex-col">
      <Header />
      {view === 'chat' && <ChatView />}
      {view === 'settings' && <SettingsView />}
      {view === 'diagnostics' && <DiagnosticsView />}
      {view === 'charter' && <CharterView />}
      {view === 'history' && <HistoryView />}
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
