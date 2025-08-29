import React, { useState, useRef, useEffect } from 'react';
import useSpeechToText from 'react-hook-speech-to-text';
import './App.css';

// Interface definitions for type safety
interface TranscriptItem {
  id: string;
  speaker: 'speaker1' | 'speaker2';
  text: string;
  timestamp: number;
}

interface SpeakerNames {
  speaker1: string;
  speaker2: string;
}

interface ResultType {
  transcript: string;
  timestamp: number;
}

function App() {
  // State management for recording and UI
  const [isRecording, setIsRecording] = useState(false);
  const [currentSpeaker, setCurrentSpeaker] = useState<'speaker1' | 'speaker2'>('speaker1');
  const [transcriptItems, setTranscriptItems] = useState<TranscriptItem[]>([]);
  const [speakerNames, setSpeakerNames] = useState<SpeakerNames>({
    speaker1: 'Verkoopmedewerker',
    speaker2: 'Klant'
  });
  const [showNameInput, setShowNameInput] = useState(false);
  const [conversationTitle, setConversationTitle] = useState('Verkoopgesprek');
  const [recordingStartTime, setRecordingStartTime] = useState<number | null>(null);
  const [recordingDuration, setRecordingDuration] = useState(0);
  const [lastProcessedResult, setLastProcessedResult] = useState<string>('');
  
  const transcriptRef = useRef<HTMLDivElement>(null);

  // Speech-to-text hook configuration
  const {
    error,
    interimResult,
    isRecording: speechIsRecording,
    results,
    startSpeechToText,
    stopSpeechToText,
  } = useSpeechToText({
    continuous: true,
    useLegacyResults: false,
    speechRecognitionProperties: {
      interimResults: true,
      lang: 'nl-NL'
    }
  });

  // Sync recording state with speech recognition
  useEffect(() => {
    setIsRecording(speechIsRecording);
  }, [speechIsRecording]);

  // Auto-scroll transcript to bottom
  useEffect(() => {
    if (transcriptRef.current) {
      transcriptRef.current.scrollTop = transcriptRef.current.scrollHeight;
    }
  }, [transcriptItems, interimResult]);

  // Process new speech recognition results
  useEffect(() => {
    if (results.length > 0) {
      const newResults = results.slice(-1);
      const result = newResults[0] as ResultType;
      const newText = result.transcript;
      
      // Only add transcript if text is not empty, not just whitespace, and not a duplicate
      if (newText && newText.trim().length > 0 && newText.trim() !== lastProcessedResult) {
        // Use the current speaker at the time the text is being added
        const newItem: TranscriptItem = {
          id: `${currentSpeaker}-${Date.now()}-${Math.random()}`,
          speaker: currentSpeaker,
          text: newText.trim(),
          timestamp: result.timestamp
        };
        setTranscriptItems(prev => [...prev, newItem]);
        setLastProcessedResult(newText.trim());
      }
    }
  }, [results, lastProcessedResult, currentSpeaker]);

  // Toggle recording on/off
  const handleToggleRecording = () => {
    if (isRecording) {
      stopSpeechToText();
      setLastProcessedResult('');
      setRecordingDuration(0);
      setRecordingStartTime(null);
    } else {
      const startTime = Date.now();
      setRecordingStartTime(startTime);
      setRecordingDuration(0);
      setLastProcessedResult('');
      startSpeechToText();
    }
  };

  // Switch between speakers
  const switchSpeaker = () => {
    setCurrentSpeaker(currentSpeaker === 'speaker1' ? 'speaker2' : 'speaker1');
  };

  // Update speaker names
  const handleNameChange = (speaker: 'speaker1' | 'speaker2', name: string) => {
    setSpeakerNames(prev => ({
      ...prev,
      [speaker]: name.trim() || (speaker === 'speaker1' ? 'Verkoopmedewerker' : 'Klant')
    }));
  };

  // Save speaker names
  const saveNames = () => {
    setShowNameInput(false);
  };

  // Clear transcript and reset conversation
  const clearTranscript = () => {
    setTranscriptItems([]);
    setConversationTitle('Verkoopgesprek');
  };

  // Export transcript as TXT file
  const downloadAsTxt = () => {
    if (transcriptItems.length === 0) return;

    const transcriptText = `TRANSCRIPT: ${conversationTitle}
Datum: ${new Date().toLocaleDateString('nl-NL')}
Tijd: ${new Date().toLocaleTimeString('nl-NL')}
${'='.repeat(50)}

${transcriptItems.map(item => {
      const time = new Date(item.timestamp).toLocaleTimeString();
      const speaker = item.speaker === 'speaker1' ? speakerNames.speaker1 : speakerNames.speaker2;
      return `[${time}] ${speaker}: ${item.text}`;
    }).join('\n\n')}

${'='.repeat(50)}
Einde transcript`;

    const blob = new Blob([transcriptText], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `transcript-${conversationTitle.replace(/[^a-zA-Z0-9]/g, '-')}-${new Date().toISOString().slice(0, 19).replace(/:/g, '-')}.txt`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  // Export transcript as Word document
  const downloadAsWord = () => {
    if (transcriptItems.length === 0) return;

    const transcriptHtml = `
      <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
      <head>
        <meta charset='utf-8'>
        <title>${conversationTitle}</title>
        <style>
          body { font-family: Arial, sans-serif; margin: 20px; }
          .header { text-align: center; margin-bottom: 30px; }
          .speaker1 { color: #667eea; font-weight: bold; }
          .speaker2 { color: #ff6b6b; font-weight: bold; }
          .timestamp { color: #666; font-size: 0.9em; }
          .text { margin-bottom: 15px; }
          .divider { border-top: 2px solid #ddd; margin: 20px 0; }
        </style>
      </head>
      <body>
        <div class="header">
          <h1>${conversationTitle}</h1>
          <p><strong>Datum:</strong> ${new Date().toLocaleDateString('nl-NL')}</p>
          <p><strong>Tijd:</strong> ${new Date().toLocaleTimeString('nl-NL')}</p>
        </div>
        <div class="divider"></div>
        ${transcriptItems.map(item => {
          const time = new Date(item.timestamp).toLocaleTimeString();
          const speaker = item.speaker === 'speaker1' ? speakerNames.speaker1 : speakerNames.speaker2;
          const speakerClass = item.speaker === 'speaker1' ? 'speaker1' : 'speaker2';
          return `
            <div class="text">
              <span class="timestamp">[${time}]</span> 
              <span class="${speakerClass}">${speaker}:</span> 
              ${item.text}
            </div>
          `;
        }).join('')}
        <div class="divider"></div>
        <p><em>Einde transcript</em></p>
      </body>
      </html>
    `;

    const blob = new Blob([transcriptHtml], { type: 'application/msword' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `transcript-${conversationTitle.replace(/[^a-zA-Z0-9]/g, '-')}-${new Date().toISOString().slice(0, 19).replace(/:/g, '-')}.doc`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  // Format duration from milliseconds to MM:SS
  const formatDuration = (milliseconds: number) => {
    const totalSeconds = Math.floor(milliseconds / 1000);
    const minutes = Math.floor(totalSeconds / 60);
    const seconds = totalSeconds % 60;
    return `${minutes.toString().padStart(2, '0')}:${seconds.toString().padStart(2, '0')}`;
  };

  // Update recording timer every second
  useEffect(() => {
    let timer: number;
    
    if (isRecording && recordingStartTime) {
      timer = window.setInterval(() => {
        const currentTime = Date.now();
        const elapsed = currentTime - recordingStartTime;
        setRecordingDuration(elapsed);
      }, 1000);
    }
    
    return () => {
      if (timer) {
        window.clearInterval(timer);
      }
    };
  }, [isRecording, recordingStartTime]);

  // Error state display
  if (error) {
  return (
      <div className="app">
        <div className="error-container">
          <h1>Speech Recognition Error</h1>
          <p>Web Speech API is not available in this browser 🤷‍</p>
          <p className="error-details">{error}</p>
        </div>
      </div>
    );
  }

  // Main application UI
  return (
    <div className="app">
      <div className="container">
        {/* Recording status and controls */}
        <div className="recording-status">
          <div className={`status-indicator ${isRecording ? 'recording' : ''}`}>
            <div className="status-dot"></div>
            <span className="status-text">
              {isRecording ? 'Opname actief' : 'Niet opnemen'}
            </span>
          </div>
          <div className="current-speaker-display">
            <span className="speaker-label">Huidige spreker:</span>
            <span 
              className="speaker-name"
              style={{ 
                color: currentSpeaker === 'speaker1' ? '#667eea' : '#ff6b6b' 
              }}
            >
              {currentSpeaker === 'speaker1' ? speakerNames.speaker1 : speakerNames.speaker2}
            </span>
          </div>
          <div className="recording-timer">
            <span className="timer-label">Opname duurt:</span>
            <span className="timer-value">{formatDuration(recordingDuration)}</span>
          </div>
        </div>

        {/* Main recording button */}
        <div className="primary-controls">
          <button 
            className={`record-button ${isRecording ? 'recording' : ''}`}
            onClick={handleToggleRecording}
          >
            <span className="button-icon">
              {isRecording ? '⏹' : '▶'}
            </span>
            <span className="button-text">
              {isRecording ? 'Stop Opname' : 'Start Opname'}
            </span>
          </button>
        </div>

        {/* Main content area */}
        <div className="main-content">
          {/* Live transcript display */}
          <div className="transcript-section">
            <div className="transcript-header">
              <h2>Live Transcript</h2>
              <div className="speaker-stats">
                <div className="speaker-stat">
                  <span className="speaker-stat-label">{speakerNames.speaker1}:</span>
                  <span className="speaker-stat-percentage">
                    {transcriptItems.length > 0 
                      ? (() => {
                          const speaker1Items = transcriptItems.filter(item => item.speaker === 'speaker1');
                          const speaker2Items = transcriptItems.filter(item => item.speaker === 'speaker2');
                          const totalItems = speaker1Items.length + speaker2Items.length;
                          return Math.round((speaker1Items.length / totalItems) * 100);
                        })()
                      : 0}%
                  </span>
                </div>
                <div className="speaker-stat">
                  <span className="speaker-stat-label">{speakerNames.speaker2}:</span>
                  <span className="speaker-stat-percentage">
                    {transcriptItems.length > 0 
                      ? (() => {
                          const speaker1Items = transcriptItems.filter(item => item.speaker === 'speaker1');
                          const speaker2Items = transcriptItems.filter(item => item.speaker === 'speaker2');
                          const totalItems = speaker1Items.length + speaker2Items.length;
                          return Math.round((speaker2Items.length / totalItems) * 100);
                        })()
                      : 0}%
                  </span>
                </div>
              </div>
            </div>
            
            {/* Transcript items container */}
            <div className="transcript-container">
              <div className="transcript-content" ref={transcriptRef}>
                {transcriptItems.map((item) => (
                  <div 
                    key={item.id}
                    className="transcript-item"
                    style={{ 
                      borderLeftColor: item.speaker === 'speaker1' ? '#667eea' : '#ff6b6b'
                    }}
                  >
                    <div className="transcript-meta">
                      <span 
                        className="speaker-tag"
                        style={{ 
                          backgroundColor: item.speaker === 'speaker1' ? '#667eea' : '#ff6b6b'
                        }}
                      >
                        {item.speaker === 'speaker1' ? speakerNames.speaker1 : speakerNames.speaker2}
                      </span>
                      <span className="timestamp">
                        {new Date(item.timestamp).toLocaleTimeString()}
                      </span>
                    </div>
                    <div className="transcript-text">{item.text}</div>
                  </div>
                ))}
                
                {/* Live interim result display */}
                {interimResult && (
                  <div className="transcript-item interim">
                    <div className="transcript-meta">
                      <span 
                        className="speaker-tag interim"
                        style={{ 
                          backgroundColor: currentSpeaker === 'speaker1' ? '#667eea' : '#ff6b6b'
                        }}
                      >
                        {currentSpeaker === 'speaker1' ? speakerNames.speaker1 : speakerNames.speaker2} (live)
                      </span>
                    </div>
                    <div className="transcript-text">{interimResult}</div>
                  </div>
                )}
                
                {/* Empty state when no transcript */}
                {transcriptItems.length === 0 && !interimResult && (
                  <div className="empty-state">
                    <div className="empty-icon">🎤</div>
                    <p className="empty-text">Klik "Start Opname" om te beginnen</p>
                  </div>
                )}
              </div>
            </div>
          </div>

          {/* Control panel sidebar */}
          <div className="control-panel">
            {/* Conversation settings */}
            <div className="panel-section">
              <h3 className="section-title">Gesprek Instellingen</h3>
              <div className="input-group">
                <label htmlFor="conversation-title">Gesprekstitel</label>
                <input
                  id="conversation-title"
                  type="text"
                  value={conversationTitle}
                  onChange={(e) => setConversationTitle(e.target.value)}
                  placeholder="Voer gesprekstitel in..."
                  className="form-input"
                />
              </div>
            </div>
            
            {/* Speaker management */}
            <div className="panel-section">
              <h3 className="section-title">Spreker Beheer</h3>
              <div className="speaker-switch">
                <button 
                  className="switch-button"
                  onClick={switchSpeaker}
                >
                  <span className="switch-icon">🔄</span>
                  <span className="switch-text">
                    Wissel naar {currentSpeaker === 'speaker1' ? speakerNames.speaker2 : speakerNames.speaker1}
                  </span>
                </button>
              </div>
              
              <div className="speaker-names">
                <button 
                  className="edit-names-button"
                  onClick={() => setShowNameInput(!showNameInput)}
                >
                  <span className="button-icon">✏️</span>
                  <span className="button-text">Bewerk Namen</span>
                </button>
                
                {/* Speaker name editing form */}
                {showNameInput && (
                  <div className="names-form">
                    <div className="input-group">
                      <label htmlFor="speaker1-name">Verkoopmedewerker</label>
                      <input
                        id="speaker1-name"
                        type="text"
                        value={speakerNames.speaker1}
                        onChange={(e) => handleNameChange('speaker1', e.target.value)}
                        placeholder="Naam verkoopmedewerker"
                        className="form-input"
                      />
                    </div>
                    <div className="input-group">
                      <label htmlFor="speaker2-name">Klant</label>
                      <input
                        id="speaker2-name"
                        type="text"
                        value={speakerNames.speaker2}
                        onChange={(e) => handleNameChange('speaker2', e.target.value)}
                        placeholder="Naam klant"
                        className="form-input"
                      />
                    </div>
                    <button 
                      className="save-button"
                      onClick={saveNames}
                    >
                      <span className="button-icon">💾</span>
                      <span className="button-text">Opslaan</span>
                    </button>
                  </div>
                )}
              </div>
            </div>

            {/* Transcript management */}
            <div className="panel-section">
              <h3 className="section-title">Transcript Beheer</h3>
              <div className="action-buttons">
                <button 
                  className="action-button danger"
                  onClick={clearTranscript}
                >
                  <span className="button-icon">🗑️</span>
                  <span className="button-text">Transcript Wissen</span>
                </button>
              </div>
            </div>

            {/* Export options */}
            {transcriptItems.length > 0 && (
              <div className="panel-section">
                <h3 className="section-title">Export</h3>
                <div className="export-buttons">
                  <button 
                    className="export-button primary"
                    onClick={downloadAsTxt}
                  >
                    <span className="button-icon">📄</span>
                    <span className="button-text">Download TXT</span>
                  </button>
                  <button 
                    className="export-button secondary"
                    onClick={downloadAsWord}
                  >
                    <span className="button-icon">📝</span>
                    <span className="button-text">Download Word</span>
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

export default App;
