import { createRoot } from 'react-dom/client';
import { t } from '../core/i18n';
import { App } from './App';
import './styles.css';

document.title = t('app.title');
createRoot(document.getElementById('root')!).render(<App />);
