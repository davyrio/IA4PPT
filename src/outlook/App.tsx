import ChatView from './ui/ChatView';
import Header from './ui/Header';
import Journal from './ui/Journal';
import OutlookSettings from './ui/OutlookSettings';
import { startTrial } from './dev';
import { OutlookProvider, useOutlook } from './store';
import HistoryView from '../ui/views/HistoryView';
import SettingsView from '../ui/views/SettingsView';

if (import.meta.env.DEV) startTrial();

function Shell() {
  const { view } = useOutlook();
  return (
    <div className="flex h-full flex-col">
      <Header />
      {view === 'chat' && <ChatView />}
      {view === 'settings' && (
        <SettingsView>
          <OutlookSettings />
        </SettingsView>
      )}
      {view === 'history' && <HistoryView />}
      {view === 'journal' && <Journal />}
    </div>
  );
}

export default function App() {
  return (
    <OutlookProvider>
      <Shell />
    </OutlookProvider>
  );
}
