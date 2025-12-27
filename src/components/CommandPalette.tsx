import * as React from 'react';
import {
  Dialog,
  DialogType,
  TextField,
  Text,
  Persona,
  PersonaSize,
  Icon
} from '@fluentui/react';
import { IProcess } from '../models/IProcess';
import styles from './CommandPalette.module.scss';



export interface ICommandPaletteProps {
  isOpen: boolean;
  onDismiss: () => void;
  processes: IProcess[];
  onSelectProcess: (process: IProcess) => void;
  onToggleFavorite?: (processId: number) => void;
}

export const CommandPalette: React.FC<ICommandPaletteProps> = ({
  isOpen,
  onDismiss,
  processes,
  onSelectProcess
}) => {
  const [query, setQuery] = React.useState<string>('');
  const [selectedIndex, setSelectedIndex] = React.useState<number>(0);
  const inputRef = React.useRef<HTMLInputElement>(null);

  const fuzzyMatch = (text: string, search: string): { match: boolean; score: number; highlights: number[] } => {
    const textLower = text.toLowerCase();
    const searchLower = search.toLowerCase();

    if (!search) return { match: true, score: 0, highlights: [] };

    let searchIndex = 0;
    let textIndex = 0;
    const highlights: number[] = [];
    let score = 0;
    let consecutiveMatches = 0;

    while (textIndex < textLower.length && searchIndex < searchLower.length) {
      if (textLower[textIndex] === searchLower[searchIndex]) {
        highlights.push(textIndex);
        consecutiveMatches++;
        score += consecutiveMatches * 10;
        searchIndex++;
      } else {
        consecutiveMatches = 0;
      }
      textIndex++;
    }

    const match = searchIndex === searchLower.length;
    if (match) {
      if (textLower.startsWith(searchLower)) {
        score += 100;
      }
      score += (1000 / text.length);
    }

    return { match, score, highlights };
  };

  const filteredProcesses = React.useMemo(() => {
    if (!query.trim()) {
      return processes.slice(0, 10).map(process => ({
        process,
        match: true,
        score: 0,
        titleHighlights: [],
        summaryHighlights: []
      }));
    }

    const results = processes
      .map(process => {
        const titleMatch = fuzzyMatch(process.title, query);
        const summaryMatch = fuzzyMatch(process.summary, query);
        const keywordsMatch = process.keywords.some(kw => fuzzyMatch(kw, query).match);
        const synonymsMatch = process.synonyms.some(syn => fuzzyMatch(syn, query).match);

        const totalScore = titleMatch.score * 3 + summaryMatch.score +
                          (keywordsMatch ? 50 : 0) + (synonymsMatch ? 30 : 0);

        return {
          process,
          match: titleMatch.match || summaryMatch.match || keywordsMatch || synonymsMatch,
          score: totalScore,
          titleHighlights: titleMatch.highlights,
          summaryHighlights: summaryMatch.highlights
        };
      })
      .filter(r => r.match)
      .sort((a, b) => b.score - a.score)
      .slice(0, 8);

    return results;
  }, [processes, query]);

  React.useEffect(() => {
    setSelectedIndex(0);
  }, [filteredProcesses]);

  React.useEffect(() => {
    if (isOpen) {
      setQuery('');
      setSelectedIndex(0);
      setTimeout(() => inputRef.current?.focus(), 100);
    }
  }, [isOpen]);

  const handleKeyDown = (e: React.KeyboardEvent): void => {
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setSelectedIndex(prev => Math.min(prev + 1, filteredProcesses.length - 1));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setSelectedIndex(prev => Math.max(prev - 1, 0));
    } else if (e.key === 'Enter' && filteredProcesses.length > 0) {
      e.preventDefault();
      const selected = filteredProcesses[selectedIndex];
      if (selected) {
        onSelectProcess(selected.process);
        onDismiss();
      }
    } else if (e.key === 'Escape') {
      onDismiss();
    }
  };

  const highlightText = (text: string, highlights: number[]): React.ReactNode => {
    if (!highlights || highlights.length === 0) {
      return text;
    }

    const parts: React.ReactNode[] = [];
    let lastIndex = 0;

    highlights.forEach((index, i) => {
      if (index > lastIndex) {
        parts.push(text.substring(lastIndex, index));
      }
      parts.push(
        <span key={i} className={styles.matchHighlight}>
          {text[index]}
        </span>
      );
      lastIndex = index + 1;
    });

    if (lastIndex < text.length) {
      parts.push(text.substring(lastIndex));
    }

    return parts;
  };

  const getCategoryBadgeClass = (category: string): string => {
    const classMap: Record<string, string> = {
      'HR': styles.badgeHR,
      'IT': styles.badgeIT,
      'Finance': styles.badgeFinance,
      'Legal': styles.badgeLegal,
      'Operations': styles.badgeOperations
    };
    return classMap[category] || styles.badgeOperations;
  };

  const dialogContentProps = {
    type: DialogType.normal,
    title: 'Quick Search'
  };

  const modalProps = {
    isBlocking: false,
    styles: { main: styles.dialogMain }
  };

  return (
    <Dialog
      hidden={!isOpen}
      onDismiss={onDismiss}
      dialogContentProps={dialogContentProps}
      modalProps={modalProps}
    >
      <div className={styles.searchContainer}>
        <TextField
          componentRef={inputRef as any}
          className={styles.searchInput}
          iconProps={{ iconName: 'Search' }}
          placeholder="Search processes... (try fuzzy search)"
          value={query}
          onChange={(_, newValue) => setQuery(newValue || '')}
          onKeyDown={handleKeyDown as any}
        />
        <div className={styles.keyboardHint}>
          <span className={styles.keyBadge}><Icon iconName="ChevronUp" /></span>
          <span className={styles.keyBadge}><Icon iconName="ChevronDown" /></span>
          <Text variant="small">Navigate</Text>
          <span className={styles.keyBadge}>Enter</span>
          <Text variant="small">Select</Text>
          <span className={styles.keyBadge}>Esc</span>
          <Text variant="small">Close</Text>
        </div>
      </div>

      <div className={styles.resultsContainer}>
        {filteredProcesses.length === 0 && query.trim() && (
          <div className={styles.noResults}>
            <Text variant="large">No processes found for "{query}"</Text>
          </div>
        )}

        {filteredProcesses.length === 0 && !query.trim() && (
          <div className={styles.noResults}>
            <Text variant="large">Start typing to search processes...</Text>
          </div>
        )}

        {filteredProcesses.map((result, index) => (
          <div
            key={result.process.id}
            className={`${styles.resultCard} ${index === selectedIndex ? styles.resultCardSelected : ''}`}
            onClick={() => {
              onSelectProcess(result.process);
              onDismiss();
            }}
            onMouseEnter={() => setSelectedIndex(index)}
          >
            <div className={styles.resultContent}>
              <Persona
                size={PersonaSize.size32}
                text={result.process.owner?.name || 'Unknown'}
                imageInitials={(result.process.owner?.name || 'U').split(' ').map(n => n[0]).join('')}
              />
              <div className={styles.resultText}>
                <Text className={styles.resultTitle}>
                  {highlightText(result.process.title, result.titleHighlights)}
                </Text>
                <Text className={styles.resultDescription}>
                  {highlightText(result.process.summary, result.summaryHighlights)}
                </Text>
              </div>
              <span className={`${styles.categoryBadge} ${getCategoryBadgeClass(result.process.category)}`}>
                {result.process.category}
              </span>
            </div>
          </div>
        ))}
      </div>
    </Dialog>
  );
};
