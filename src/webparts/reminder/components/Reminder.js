import * as React from 'react';
import styles from './Reminder.module.scss';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPHttpClient, HttpClient } from '@microsoft/sp-http';
import '@fortawesome/fontawesome-free/css/all.min.css';

export default class Reminder extends React.Component {
  constructor(props) {
    super(props);
    
    const { defaultDate, defaultTime } = this.getDefaultDateTime();
    this.state = {
      activePage: 'create', // 'create' | 'current' | 'history'
      to: props.userEmail || '',
      title: '',
      subject: 'Reminder: Action Required',
      body: '',
      alarmMode: 'alarm',
      alarmDate: defaultDate,
      alarmTime: defaultTime,
      status: 'idle', // 'idle' | 'sending' | 'success' | 'error'
      errorMessage: '',
      history: [],
      searchQuery: '',
      currentTime: Date.now(),
      activeAlarmAlert: null,
      isFastMode: false,
      simulatedTime: Date.now(),
      errors: { to: '', title: '', subject: '', alarmDate: '', alarmTime: '' },
      alarmSound: 'chime'
    };

    this.activeTimers = {};
  }

  getDefaultDateTime = () => {
    const defaultAlarmTime = new Date(Date.now() + 5 * 60 * 1000);
    const tzoffset = defaultAlarmTime.getTimezoneOffset() * 60000;
    const localDateObj = new Date(defaultAlarmTime - tzoffset);
    return {
      defaultDate: localDateObj.toISOString().split('T')[0],
      defaultTime: localDateObj.toISOString().slice(11, 16)
    };
  }

  getSiteUrl = () => {
    const { siteUrl } = this.props;
    return (siteUrl && siteUrl.indexOf('localhost') === -1) ? siteUrl : 'https://tmark10.sharepoint.com/sites/Test2';
  }
  componentDidMount() {
    this.loadHistoryAndSetupAlarms();
    
    // Live clock interval (every 1s) to drive active countdown badges and fast-mode ticking
    this.clockInterval = setInterval(() => {
      const now = Date.now();
      if (this.state.isFastMode) {
        const nextSimulated = this.state.simulatedTime + 60000; // Fast Mode adds 1 minute per real second
        this.setState({
          simulatedTime: nextSimulated,
          currentTime: nextSimulated
        }, () => {
          // Check if any pending alarm should trigger under simulated fast mode
          this.state.history.forEach(item => {
            if (item.status === 'Pending') {
              const targetTime = new Date(item.scheduledTime).getTime();
              if (targetTime <= this.state.simulatedTime) {
                console.log(`Fast Mode simulated clock trigger: alarm ID ${item.id}`);
                this.handleTriggerNow(item);
              }
            }
          });
        });
      } else {
        this.setState({
          simulatedTime: now,
          currentTime: now
        });
      }
    }, 1000);
  }

  componentWillUnmount() {
    if (this.clockInterval) clearInterval(this.clockInterval);
    this.stopRinging();
    
    // Clear all pending timeouts to prevent memory leaks
    Object.keys(this.activeTimers).forEach(id => {
      clearTimeout(this.activeTimers[id]);
    });
  }

  // Load history from SharePoint "Reminders" List with LocalStorage Fallback
  loadHistoryAndSetupAlarms = () => {
    const { spHttpClient } = this.props;
    const targetSiteUrl = this.getSiteUrl();
    const queryUrl = `${targetSiteUrl}/_api/web/lists/getbytitle('Reminders')/items?$select=Id,Title,To,Body,ScheduledTime,Status,Modified&$orderby=Modified desc&$top=100`;

    console.log('Loading reminders from SharePoint list: ', queryUrl);
    spHttpClient.get(queryUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'odata-version': '3.0'
      }
    })
    .then((response) => {
      if (response.ok) {
        return response.json();
      } else {
        throw new Error(`SharePoint list returned status code: ${response.status}`);
      }
    })
    .then((data) => {
      if (data && data.value) {
        console.log('Successfully loaded reminders from SharePoint list!');
        const history = data.value.map(item => ({
          id: item.Id,
          title: '',
          to: this.parseEmails(item.To),
          subject: item.Title || 'Reminder: Action Required',
          body: item.Body || '',
          scheduledTime: item.ScheduledTime || '',
          status: item.Status || 'Sent',
          timestamp: new Date(item.Modified).toLocaleString()
        }));

        this.setState({ history }, () => {
          this.restoreAndConfigureTimers();
        });
      }
    })
    .catch((error) => {
      console.warn('SharePoint List inaccessible. Falling back to local offline storage...', error);
      this.loadHistoryFromLocalStorage();
    });
  }

  restoreAndConfigureTimers = () => {
    this.state.history.forEach(item => {
      if (item.status === 'Pending') {
        const targetTime = new Date(item.scheduledTime).getTime();
        const delay = targetTime - Date.now();
        if (delay > 0) {
          this.scheduleAlarmTimer(item.id, delay);
        } else {
          this.triggerAlarm(item);
        }
      }
    });
  }

  loadHistoryFromLocalStorage = () => {
    try {
      const savedHistory = localStorage.getItem('spfx_reminder_history');
      if (savedHistory) {
        const history = JSON.parse(savedHistory);
        this.setState({ history }, () => {
          this.restoreAndConfigureTimers();
        });
      }
    } catch (e) {
      console.error('Failed to load offline local history', e);
    }
  }

  saveHistory = (history) => {
    // Sync to local state and keep local storage updated as an offline backup
    try {
      localStorage.setItem('spfx_reminder_history', JSON.stringify(history));
      this.setState({ history });
    } catch (e) {
      console.error('Failed to sync offline storage', e);
    }
  }

  // SharePoint List CRUD Operations
  saveReminderToSharePoint = (subject, toEmails, bodyContent, scheduledTime, status) => {
    const { spHttpClient } = this.props;
    const targetSiteUrl = this.getSiteUrl();
    const postUrl = `${targetSiteUrl}/_api/web/lists/getbytitle('Reminders')/items`;

    const payload = {
      Title: subject || 'Reminder: Action Required',
      To: toEmails.join(';'),
      Body: bodyContent || '',
      ScheduledTime: scheduledTime || '',
      Status: status || 'Sent'
    };

    return spHttpClient.post(postUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'odata-version': '3.0'
      },
      body: JSON.stringify(payload)
    })
    .then((response) => {
      if (response.ok) {
        return response.json().then(item => item.Id);
      } else {
        return 'loc_' + Date.now();
      }
    })
    .catch(() => {
      return 'loc_' + Date.now();
    });
  }

  updateReminderStatusInSharePoint = (id, newStatus) => {
    if (typeof id === 'string' && id.indexOf('loc_') === 0) return Promise.resolve();

    const { spHttpClient } = this.props;
    const targetSiteUrl = this.getSiteUrl();
    const updateUrl = `${targetSiteUrl}/_api/web/lists/getbytitle('Reminders')/items(${id})`;

    const payload = { Status: newStatus };

    return spHttpClient.post(updateUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata',
        'X-HTTP-Method': 'MERGE',
        'If-Match': '*',
        'odata-version': '3.0'
      },
      body: JSON.stringify(payload)
    });
  }

  deleteReminderFromSharePoint = (id) => {
    if (typeof id === 'string' && id.indexOf('loc_') === 0) return Promise.resolve();

    const { spHttpClient } = this.props;
    const targetSiteUrl = this.getSiteUrl();
    const deleteUrl = `${targetSiteUrl}/_api/web/lists/getbytitle('Reminders')/items(${id})`;

    return spHttpClient.post(deleteUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'X-HTTP-Method': 'DELETE',
        'If-Match': '*',
        'odata-version': '3.0'
      }
    });
  }

  // Synthesize notification sounds using Web Audio API or play audio file
  playChime = (soundToPlay) => {
    try {
      const sound = soundToPlay || this.state.alarmSound;
      
      const audioUrls = {
        'music1': 'https://www.soundhelix.com/examples/mp3/SoundHelix-Song-1.mp3',
        'music2': 'https://www.soundhelix.com/examples/mp3/SoundHelix-Song-8.mp3'
      };

      if (sound === 'music1' || sound === 'music2') {
        const url = audioUrls[sound];
        if (url) {
          if (this.currentAudio) {
            this.currentAudio.pause();
            this.currentAudio.currentTime = 0;
          }
          this.currentAudio = new Audio(url);
          this.currentAudio.play().catch(e => console.log('Audio play failed', e));
        }
        return;
      }

      const ctx = new (window.AudioContext || window.webkitAudioContext)();
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      
      osc.connect(gain);
      gain.connect(ctx.destination);
      
      if (sound === 'bell') {
        osc.type = 'square';
        osc.frequency.setValueAtTime(1000, ctx.currentTime);
        gain.gain.setValueAtTime(0.1, ctx.currentTime);
        osc.start();
        osc.stop(ctx.currentTime + 0.1);
        
        const osc2 = ctx.createOscillator();
        const gain2 = ctx.createGain();
        osc2.connect(gain2);
        gain2.connect(ctx.destination);
        osc2.type = 'square';
        osc2.frequency.setValueAtTime(1000, ctx.currentTime + 0.2);
        gain2.gain.setValueAtTime(0.1, ctx.currentTime + 0.2);
        osc2.start(ctx.currentTime + 0.2);
        osc2.stop(ctx.currentTime + 0.3);
      } else if (sound === 'buzzer') {
        osc.type = 'sawtooth';
        osc.frequency.setValueAtTime(150, ctx.currentTime);
        gain.gain.setValueAtTime(0.3, ctx.currentTime);
        gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.8);
        osc.start();
        osc.stop(ctx.currentTime + 1);
      } else {
        // default chime
        osc.type = 'sine';
        osc.frequency.setValueAtTime(659.25, ctx.currentTime); // E5
        osc.frequency.setValueAtTime(880.00, ctx.currentTime + 0.12); // A5
        gain.gain.setValueAtTime(0.25, ctx.currentTime);
        gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.45);
        osc.start();
        osc.stop(ctx.currentTime + 0.55);
      }
    } catch (e) {
      console.log('Audio Context chime not supported or allowed', e);
    }
  }

  startRinging = (item) => {
    const sound = item ? item.alarmSound : undefined;

    const isMusic = sound === 'music1' || sound === 'music2';
    
    if (isMusic) {
      this.playChime(sound);
      if (this.currentAudio) {
        this.currentAudio.loop = true;
      }
    } else {
      this.playChime(sound);
      this.ringInterval = setInterval(() => {
        this.playChime(sound);
      }, 1500);
    }
  }

  stopRinging = () => {
    if (this.ringInterval) {
      clearInterval(this.ringInterval);
      this.ringInterval = null;
    }
    if (this.currentAudio) {
      this.currentAudio.pause();
      this.currentAudio.currentTime = 0;
      this.currentAudio = null;
    }
  }

  // Schedule a client-side timer
  scheduleAlarmTimer = (id, delay) => {
    if (this.activeTimers[id]) clearTimeout(this.activeTimers[id]);
    
    this.activeTimers[id] = setTimeout(() => {
      const item = this.state.history.find(h => h.id === id);
      if (item && item.status === 'Pending') {
        this.triggerAlarm(item);
      }
      delete this.activeTimers[id];
    }, delay);
  }

  // email sending from customCommon.js
  sendEmailRequest = (toEmails, subject, bodyContent) => {
    const { httpClient } = this.props;

    // 1. Primary: Power Automate Cloud Mail Hook (Exact logic from customCommon.js)
    if (httpClient) {
      // Power Automate HTTP POST Webhook Trigger endpoint URL
      const paUrl = "https://defaultaed8bedce90f40bfbaf09546e96f9d.1f.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/0f188a9ae0ff4b439c0a42c4ba35a377/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=uOKrWSGf1GdOTOmpKdHGv4nfE1bbAcQXeTOscNk2DFs";
      
      const paPayload = {
        "LogTitle": "Reminder App Dispatch",
        "EmailTo": toEmails.join(';'),
        "EmailCC": "",
        "EmailSubject": subject,
        "EmailBody": bodyContent.replace(/\n/g, '<br/>')
      };

      console.log('Attempting primary email dispatch via Power Automate Webhook...');
      return httpClient.post(paUrl, HttpClient.configurations.v1, {
        headers: {
          'Accept': 'application/json',
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(paPayload)
      })
      .then((response) => {
        if (response.ok) {
          console.log('Primary Power Automate email dispatch succeeded!');
          return {
            ok: true,
            status: 200,
            json: () => Promise.resolve({})
          };
        } else {
          console.warn(`Power Automate webhook returned status ${response.status}. Triggering robust SharePoint REST fallback...`);
          return this.fallbackSharePointEmail(toEmails, subject, bodyContent);
        }
      })
      .catch((paError) => {
        console.warn('Power Automate webhook dispatch failed. Triggering robust SharePoint REST fallback...', paError);
        return this.fallbackSharePointEmail(toEmails, subject, bodyContent);
      });
    }

    // Fallback: If HTTP client is not available in props, try SharePoint REST
    return this.fallbackSharePointEmail(toEmails, subject, bodyContent);
  }

  // Classical SharePoint REST email fallback utility
  fallbackSharePointEmail = (toEmails, subject, bodyContent) => {
    const { spHttpClient } = this.props;
    const restUrl = `${this.getSiteUrl()}/_api/SP.Utilities.Utility.SendEmail`;
    console.log('Attempting tertiary email dispatch via classic SharePoint REST SendEmail utility...');

    const mailObject = {
      properties: {
        __metadata: { type: "SP.Utilities.EmailProperties" },
        From: '',
        To: { results: toEmails },
        CC: { results: [] },
        Subject: subject,
        Body: bodyContent.replace(/\n/g, '<br/>'),
        AdditionalHeaders: {
          __metadata: { type: "Collection(SP.KeyValue)" },
          results: [{
            __metadata: { type: 'SP.KeyValue' },
            Key: "content-type",
            Value: 'text/html',
            ValueType: "Edm.String"
          }]
        }
      }
    };

    return spHttpClient.post(restUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=verbose',
        'Content-Type': 'application/json;odata=verbose',
        'odata-version': '3.0'
      },
      body: JSON.stringify(mailObject)
    });
  }

  updateHistoryStatus = (itemId, newStatus) => {
    const updatedHistory = this.state.history.map(h => {
      if (h.id === itemId) {
        return {
          ...h,
          status: newStatus,
          timestamp: new Date().toLocaleString()
        };
      }
      return h;
    });
    this.saveHistory(updatedHistory);
  }

  triggerAlarm = (item) => {
    this.startRinging(item);
    this.setState({ activeAlarmAlert: item });

    this.sendEmailRequest(item.to, `[ALARM] ${item.subject}`, item.body)
    .then((response) => {
      const newStatus = response.ok ? 'Sent' : 'Error';
      this.updateReminderStatusInSharePoint(item.id, newStatus);
      this.updateHistoryStatus(item.id, newStatus);
    })
    .catch(() => {
      this.updateReminderStatusInSharePoint(item.id, 'Error');
      this.updateHistoryStatus(item.id, 'Error');
    });
  }

  handleChange = (e) => {
    const { name, value } = e.target;
    this.setState({ [name]: value, status: 'idle', errorMessage: '' }, () => {
      if (name === 'to') this.validateTo(value);
      if (name === 'title') this.validateTitle(value);
      if (name === 'subject') this.validateSubject(value);
      if (name === 'alarmDate' || name === 'alarmTime') this.validateAlarmSchedule();
      if (name === 'alarmSound') this.playChime(); // Preview the sound when changed
    });
  }

  // Parse comma/semicolon emails into trimmed array
  parseEmails = (emailStr) => {
    if (!emailStr) return [];
    return emailStr
      .split(/[;,]/)
      .map(email => email.trim())
      .filter(email => email.length > 0);
  }

  // Time preset application helper
  applyTimePreset = (minutesToAdd) => {
    const targetDate = new Date(this.state.simulatedTime + minutesToAdd * 60 * 1000);
    const tzoffset = targetDate.getTimezoneOffset() * 60000;
    const localDateObj = new Date(targetDate - tzoffset);
    const alarmDate = localDateObj.toISOString().split('T')[0];
    const alarmTime = localDateObj.toISOString().slice(11, 16);
    this.setState({ alarmDate, alarmTime, alarmMode: 'alarm', status: 'idle', errorMessage: '' }, () => {
      this.validateAlarmSchedule();
    });
  }

  toggleFastMode = () => {
    const nextFast = !this.state.isFastMode;
    this.setState({
      isFastMode: nextFast,
      simulatedTime: Date.now() // Reset simulated clock starting point to real-time now upon toggle
    });
  }


  createFormInput = (type, id, name, value, placeholder, label, required = false, error = false) => {
    const labelStyle = { fontWeight: '700', color: '#4b5563', marginBottom: '0.5rem' };
    return React.createElement('div', { className: styles.inputGroup, style: { marginBottom: '1rem' } },
      React.createElement('label', { htmlFor: id, style: labelStyle },
        label,
        required ? React.createElement('span', { className: styles.required }, '*') : null
      ),
      React.createElement('input', {
        type,
        id,
        name,
        value,
        onChange: this.handleChange,
        placeholder,
        className: `${type === 'time' || type === 'date' ? styles.timeInput : styles.reminderText} ${error ? styles.inputError : ''}`,
        required
      })
    );
  }

  canAddReminder = () => {
    const { to, title, subject, alarmMode, alarmDate, alarmTime, errors } = this.state;
    const isToValid = to.trim().length > 0 && !errors.to;
    const isTitleValid = title.trim().length >= 2 && title.trim().length <= 50 && !errors.title;
    const isSubValid = subject.trim().length >= 3 && subject.trim().length <= 100 && !errors.subject;
    
    if (alarmMode === 'alarm') {
      const isDateValid = !!alarmDate && !errors.alarmDate;
      const isTimeValid = !!alarmTime && !errors.alarmTime;
      return isToValid && isTitleValid && isSubValid && isDateValid && isTimeValid;
    }
    return isToValid && isTitleValid && isSubValid;
  }

  // Real-time Field Validators
  validateTo = (value) => {
    const val = value !== undefined ? value : this.state.to;
    let err = '';
    if (!val.trim()) {
      err = 'Recipient email is required';
    } else {
      const toEmails = this.parseEmails(val);
      if (toEmails.length === 0) {
        err = 'Please enter a valid email address';
      } else {
        const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
        const allValid = toEmails.every(email => emailRegex.test(email));
        if (!allValid) {
          err = 'One or more email addresses are invalid';
        }
      }
    }
    this.setState(prevState => ({
      errors: { ...prevState.errors, to: err }
    }));
    return !err;
  }

  validateTitle = (value) => {
    const val = value !== undefined ? value : this.state.title;
    let err = '';
    if (!val.trim()) {
      err = 'Title is required';
    } else if (val.trim().length < 2) {
      err = 'Title must be at least 2 characters';
    } else if (val.trim().length > 50) {
      err = 'Title must be less than 50 characters';
    }
    this.setState(prevState => ({
      errors: { ...prevState.errors, title: err }
    }));
    return !err;
  }

  validateSubject = (value) => {
    const val = value !== undefined ? value : this.state.subject;
    let err = '';
    if (!val.trim()) {
      err = 'Reminder subject is required';
    } else if (val.trim().length < 3) {
      err = 'Reminder subject must be at least 3 characters';
    } else if (val.trim().length > 100) {
      err = 'Reminder subject must be less than 100 characters';
    }
    this.setState(prevState => ({
      errors: { ...prevState.errors, subject: err }
    }));
    return !err;
  }

  validateAlarmSchedule = (dateVal, timeVal) => {
    const d = dateVal !== undefined ? dateVal : this.state.alarmDate;
    const t = timeVal !== undefined ? timeVal : this.state.alarmTime;
    let dateErr = '';
    let timeErr = '';
    
    if (this.state.alarmMode === 'alarm') {
      if (!d) {
        dateErr = 'Trigger date is required';
      }
      if (!t) {
        timeErr = 'Trigger time is required';
      }
      
      if (d && t) {
        const targetTime = new Date(`${d}T${t}`).getTime();
        const now = this.state.simulatedTime;
        if (targetTime <= now) {
          timeErr = 'Cannot set alarm for a past date/time';
        }
      }
    }
    
    this.setState(prevState => ({
      errors: { 
        ...prevState.errors, 
        alarmDate: dateErr,
        alarmTime: timeErr
      }
    }));
    return !dateErr && !timeErr;
  }



  // Handle final submission in Stage 3
  handleSend = (e) => {
    e.preventDefault();
    const { to, title, subject, body, alarmMode, alarmDate, alarmTime, history } = this.state;

    const isToValid = this.validateTo();
    const isTitleValid = this.validateTitle();
    const isSubValid = this.validateSubject();
    if (!isToValid || !isTitleValid || !isSubValid) {
      this.setState({ status: 'error', errorMessage: 'Please resolve input errors before proceeding.' });
      return;
    }

    const toEmails = this.parseEmails(to);
    const combinedAlarmTime = `${alarmDate}T${alarmTime}`;
    const finalBody = body ? body : `This is an automated reminder email for the alarm scheduled for ${new Date(combinedAlarmTime).toLocaleString()}!`;

    // Mode: Alarm - Client side schedule
    if (alarmMode === 'alarm') {
      const isScheduleValid = this.validateAlarmSchedule();
      if (!isScheduleValid) {
        this.setState({ status: 'error', errorMessage: 'Please select a valid future date and time.' });
        return;
      }

      const targetTime = new Date(combinedAlarmTime).getTime();
      const delay = targetTime - this.state.simulatedTime;

      // Save to SharePoint List first, then instantiate local scheduler timer with the new ID
      this.saveReminderToSharePoint(subject || 'Reminder: Action Required', toEmails, finalBody, combinedAlarmTime, 'Pending')
      .then((spId) => {
        const newAlarm = {
          id: spId,
          title: title || '',
          to: toEmails,
          subject: subject || 'Reminder: Action Required',
          body: finalBody,
          scheduledTime: combinedAlarmTime,
          status: 'Pending',
          timestamp: new Date().toLocaleString(),
          alarmSound: this.state.alarmSound
        };

        const updatedHistory = [newAlarm, ...history];
        this.saveHistory(updatedHistory);
        
        if (delay > 0) {
          this.scheduleAlarmTimer(newAlarm.id, delay);
        } else {
          this.triggerAlarm(newAlarm);
        }
        this.playChime();

        // Reset Wizard state & compose fields upon scheduling
        this.setState({
          to: this.props.userEmail || '',
          title: '',
          subject: 'Reminder: Action Required',
          body: '',
          status: 'success',
          activePage: 'current', // Direct user immediately to active alarms page
          errors: { to: '', title: '', subject: '', alarmDate: '', alarmTime: '' }
        });
      });
      return;
    }

    // Mode: Send Now - Dispatch immediately
    this.setState({ status: 'sending', errorMessage: '' });

    this.sendEmailRequest(toEmails, subject || 'Reminder: Action Required', finalBody)
    .then((response) => {
      if (response.ok) {
        // Save to SharePoint List as successfully Sent
        this.saveReminderToSharePoint(subject || 'Reminder: Action Required', toEmails, finalBody, 'Immediate', 'Sent')
        .then((spId) => {
          const newRecord = {
            id: spId,
            title: title || '',
            to: toEmails,
            subject: subject || 'Reminder: Action Required',
            body: finalBody,
            scheduledTime: 'Immediate',
            status: 'Sent',
            timestamp: new Date().toLocaleString()
          };

          const updatedHistory = [newRecord, ...history];
          this.saveHistory(updatedHistory);
          this.playChime();

          this.setState({
            status: 'success',
            to: this.props.userEmail || '',
            title: '',
            subject: 'Reminder: Action Required',
            body: '',
            activePage: 'history' // Direct user immediately to history page
          });
        });
      } else {
        response.json().then((err) => {
          const errMsg = err && err.error && err.error.message ? err.error.message.value : 'Failed to dispatch email REST endpoint.';
          this.setState({ status: 'error', errorMessage: errMsg });
        }).catch(() => {
          this.setState({ status: 'error', errorMessage: `HTTP ${response.status}: Failed to send email. Check API permissions.` });
        });
      }
    })
    .catch((error) => {
      this.setState({ status: 'error', errorMessage: error.message || 'An unexpected error occurred during dispatch.' });
    });
  }

  // Cancel pending alarm and delete from database
  handleDeleteRecord = (id) => {
    if (this.activeTimers[id]) {
      clearTimeout(this.activeTimers[id]);
      delete this.activeTimers[id];
    }
    // Delete from SharePoint list
    this.deleteReminderFromSharePoint(id);

    const updatedHistory = this.state.history.filter(h => h.id !== id);
    this.saveHistory(updatedHistory);
  }

  // Trigger pending alarm immediately upon user request
  handleTriggerNow = (item) => {
    if (this.activeTimers[item.id]) {
      clearTimeout(this.activeTimers[item.id]);
      delete this.activeTimers[item.id];
    }
    this.triggerAlarm(item);
  }

  // Wipe the completed / sent records, but preserve active ones
  handleClearLogs = () => {
    // Delete completed / failed history records from SharePoint list
    this.state.history.forEach(item => {
      if (item.status !== 'Pending') {
        this.deleteReminderFromSharePoint(item.id);
      }
    });

    const activeAlarms = this.state.history.filter(h => h.status === 'Pending');
    this.saveHistory(activeAlarms);
  }
  // Format pending countdown into human readable format
  getCountdownText = (scheduledTimeStr) => {
    const diff = new Date(scheduledTimeStr).getTime() - this.state.currentTime;
    if (diff <= 0) return 'Triggering...';
    
    const secs = Math.floor(diff / 1000) % 60;
    const mins = Math.floor(diff / 60000) % 60;
    const hours = Math.floor(diff / 3600000);

    const parts = [];
    if (hours > 0) parts.push(`${hours}h`);
    if (mins > 0 || hours > 0) parts.push(`${mins}m`);
    parts.push(`${secs}s`);

    return `Alarm in ${parts.join(' ')}`;
  }

  getFontAwesomeIcons = () => ({
    compose: React.createElement('i', { className: `fa-solid fa-pen-to-square ${styles.navIcon}`, style: { fontSize: '18px' }, key: 'composeIcon' }),
    bell: React.createElement('i', { className: `fa-solid fa-bell ${styles.navIcon}`, style: { fontSize: '18px' }, key: 'bellIcon' }),
    history: React.createElement('i', { className: `fa-solid fa-clock-rotate-left ${styles.navIcon}`, style: { fontSize: '18px' }, key: 'historyIcon' }),
    mail: React.createElement('i', { className: `fa-solid fa-envelope ${styles.recipientIcon}`, style: { fontSize: '16px' }, key: 'mailIcon' }),
    clock: React.createElement('i', { className: `fa-solid fa-clock ${styles.recipientIcon}`, style: { fontSize: '16px' }, key: 'clockIcon' }),
    user: React.createElement('i', { className: `fa-solid fa-user ${styles.recipientIcon}`, style: { fontSize: '16px' }, key: 'userIcon' }),
    trash: React.createElement('i', { className: `fa-solid fa-trash ${styles.trashIcon}`, style: { fontSize: '18px' }, key: 'trashIcon' }),
    play: React.createElement('i', { className: `fa-solid fa-play ${styles.playIcon}`, style: { fontSize: '18px' }, key: 'playIcon' }),
    success: React.createElement('i', { className: `fa-solid fa-circle-check ${styles.alertIcon}`, style: { fontSize: '18px' }, key: 'successIcon' }),
    error: React.createElement('i', { className: `fa-solid fa-circle-xmark ${styles.alertIcon}`, style: { fontSize: '18px' }, key: 'errorIcon' }),
    alarm: React.createElement('i', { className: `fa-solid fa-stopwatch`, style: { fontSize: '80px' }, key: 'largeAlarmIcon' })
  });

  createRecipientInput = (to, userIcon, mailIcon) => {
    const toError = this.state.errors.to;
    const suggestButton = this.props.userEmail && to !== this.props.userEmail ? React.createElement('div', { className: styles.emailSuggest },
      React.createElement('button', {
        type: 'button',
        className: styles.suggestBadge,
        onClick: () => this.setState({ to: this.props.userEmail, status: 'idle', errorMessage: '' }, () => this.validateTo())
      },
        mailIcon,
        `Use my email (${this.props.userEmail})`
      )
    ) : null;

    return React.createElement('div', { className: styles.inputGroup, style: { marginBottom: '1.5rem' } },
      React.createElement('label', { htmlFor: 'to', style: { fontWeight: '700', color: '#4b5563', marginBottom: '0.5rem' } },
        'Recipient Email(s) ',
        React.createElement('span', { className: styles.required }, '*')
      ),
      React.createElement('div', { className: styles.inputIconWrapper },
        userIcon,
        React.createElement('input', {
          type: 'text',
          id: 'to',
          name: 'to',
          value: to,
          onChange: this.handleChange,
          placeholder: 'recipient@example.com (split multiple with comma)',
          className: `${styles.input} ${styles.hasIcon} ${toError ? styles.inputError : ''}`,
          required: true
        })
      ),
      suggestButton
    );
  }

  renderErrorsList = () => {
    const hasErrors = this.state.errors && (this.state.errors.to || this.state.errors.title || this.state.errors.subject || this.state.errors.alarmDate || this.state.errors.alarmTime);
    if (!hasErrors) return null;

    const errorFields = ['to', 'title', 'subject', 'alarmDate', 'alarmTime'];
    return React.createElement('div', { className: styles.validationErrors, key: 'valErrors' },
      ...errorFields.map(field => 
        this.state.errors[field] ? React.createElement('div', { className: styles.errorItem, key: field },
          React.createElement('span', { className: styles.errorIcon }, '⚠️'),
          this.state.errors[field]
        ) : null
      )
    );
  }

  createDateTimeFields = (alarmDate, alarmTime, alarmSound = 'chime') => {
    const dateErrors = this.state.errors.alarmDate;
    const timeErrors = this.state.errors.alarmTime;
    return React.createElement('div', null,
      React.createElement('div', { className: styles.inputGroupRow, style: { marginTop: '10px' } },
        React.createElement('div', { className: styles.inputGroup, style: { flex: 1 } },
          React.createElement('label', { htmlFor: 'alarmDate', style: { fontWeight: '700', color: '#4b5563', marginBottom: '0.5rem' } }, 'Alarm Date'),
          React.createElement('input', {
            type: 'date',
            id: 'alarmDate',
            name: 'alarmDate',
            value: alarmDate,
            onChange: this.handleChange,
            className: `${styles.timeInput} ${dateErrors ? styles.inputError : ''}`,
            required: true
          })
        ),
        React.createElement('div', { className: styles.inputGroup, style: { flex: 1 } },
          React.createElement('label', { htmlFor: 'alarmTime', style: { fontWeight: '700', color: '#4b5563', marginBottom: '0.5rem' } }, 'Alarm Time'),
          React.createElement('input', {
            type: 'time',
            id: 'alarmTime',
            name: 'alarmTime',
            value: alarmTime,
            onChange: this.handleChange,
            className: `${styles.timeInput} ${timeErrors ? styles.inputError : ''}`,
            required: true
          })
        )
      ),
      React.createElement('div', { className: styles.inputGroup, style: { marginTop: '10px' } },
        React.createElement('label', { htmlFor: 'alarmSound', style: { fontWeight: '700', color: '#4b5563', marginBottom: '0.5rem' } }, 'Alarm Sound / Music'),
        React.createElement('select', {
          id: 'alarmSound',
          name: 'alarmSound',
          value: alarmSound,
          onChange: this.handleChange,
          className: styles.timeInput
        },
          React.createElement('option', { value: 'chime' }, 'Chime (Synth)'),
          React.createElement('option', { value: 'bell' }, 'Bell (Synth)'),
          React.createElement('option', { value: 'buzzer' }, 'Buzzer (Synth)'),
          React.createElement('option', { value: 'music1' }, 'Classical Music'),
          React.createElement('option', { value: 'music2' }, 'Upbeat Electronic')
        )
      )
    );
  }

  createMessageBodyInput = (body) => {
    return React.createElement('div', { className: styles.inputGroup, style: { marginTop: '1.5rem', marginBottom: '1rem' } },
      React.createElement('label', { htmlFor: 'body', style: { fontWeight: '700', color: '#4b5563', marginBottom: '0.5rem' } }, 'Message Body (optional)'),
      React.createElement('textarea', {
        id: 'body',
        name: 'body',
        value: body,
        onChange: this.handleChange,
        placeholder: 'Write any details, descriptions or instructions for the recipient here...',
        className: styles.textarea,
        rows: 3
      })
    );
  }

  render() {
    const {
      description,
      environmentMessage,
      userDisplayName
    } = this.props;
    const {
      activePage,
      to,
      title,
      subject,
      body,
      alarmDate,
      alarmTime,
      status,
      errorMessage,
      history,
      searchQuery,
      activeAlarmAlert
    } = this.state;

    const icons = this.getFontAwesomeIcons();
    const { compose: composeIcon, bell: bellIcon, history: historyIcon, mail: mailIcon, clock: clockIcon, user: userIcon, trash: trashIcon, play: playIcon, success: successIcon, error: errorIcon, alarm: largeAlarmIcon } = icons;

    // Filtered history records for search query
    const filteredHistory = history.filter(item => {
      const matchQuery = searchQuery.toLowerCase();
      return (
        item.subject.toLowerCase().includes(matchQuery) ||
        item.to.join(', ').toLowerCase().includes(matchQuery) ||
        item.body.toLowerCase().includes(matchQuery)
      );
    });

    const pendingAlarms = history.filter(item => item.status === 'Pending');

    // Build the Top Navigation Bar
    const activeRemindersCount = pendingAlarms.length;

    const successBanner = status === 'success' ? React.createElement('div', { className: `${styles.alert} ${styles.alertSuccess}`, key: 'successBanner' },
      successIcon,
      React.createElement('span', null, 'Reminder processed successfully!')
    ) : null;

    const errorBanner = status === 'error' ? React.createElement('div', { className: `${styles.alert} ${styles.alertError}`, key: 'errorBanner' },
      errorIcon,
      React.createElement('span', null, errorMessage)
    ) : null;

  const createView = React.createElement('div', { className: styles.reminderCard, key: 'createView' },
      React.createElement('form', { onSubmit: this.handleSend, className: styles.wizardBody },
        successBanner,
        errorBanner,
        
        // Recipient Email Input
        this.createRecipientInput(to, userIcon, mailIcon),

        // Title Input Row
        this.createFormInput('text', 'title', 'title', title, 'Enter title...', 'Title ', true, !!this.state.errors.title),

        // Subject Input Row
        this.createFormInput('text', 'subject', 'subject', subject, 'Enter reminder text...', 'Reminder Subject / Text ', true, !!this.state.errors.subject),

        // Date/Time fields revealed dynamically
        this.createDateTimeFields(alarmDate, alarmTime, this.state.alarmSound),

        // Optional body text
        this.createMessageBodyInput(body),

        // Validation warnings list
        this.renderErrorsList(),

        // Submit button
        React.createElement('button', {
          type: 'submit',
          className: styles.addBtnBottom,
          disabled: !this.canAddReminder() || status === 'sending'
        },
          status === 'sending' ? React.createElement('span', { className: styles.spinner }) : '➕',
          status === 'sending' ? ' Dispatching...' : ' Schedule Alarm'
        )
      )
    );



    // ==========================================
    // DYNAMIC ALARM TRIGGER MODAL OVERLAY
    // ==========================================
    const alarmModalOverlay = activeAlarmAlert ? React.createElement('div', { className: styles.modalOverlay, key: 'alarmModal' },
      React.createElement('div', { className: styles.modalCard },
        React.createElement('div', { className: styles.largePulseIcon }, largeAlarmIcon),
        React.createElement('div', { className: styles.modalHeader },
          React.createElement('h3', null, '⏰ Alarm Triggered!'),
          React.createElement('p', null, `Automated Email Reminder Sent to: ${activeAlarmAlert.to.join(', ')}`)
        ),
        React.createElement('div', { className: styles.modalBodyText },
          React.createElement('strong', { style: { display: 'block', fontSize: '1.25rem', marginBottom: '0.75rem', color: '#1e293b' } }, activeAlarmAlert.subject),
          activeAlarmAlert.body
        ),
        React.createElement('button', {
          type: 'button',
          className: styles.modalCloseBtn,
          onClick: () => {
            this.setState({ activeAlarmAlert: null });
            this.stopRinging();
          }
        }, 'Dismiss Alarm')
      )
    ) : null;

    // Welcome Dashboard Headers
    const welcomeHeader = React.createElement('div', { className: styles.welcome, key: 'welcome' },
      React.createElement('h2', null, `Well done, ${escape(userDisplayName)}!`),
      React.createElement('div', { className: styles.subtitle }, environmentMessage),
      description ? React.createElement('div', { className: styles.description }, escape(description)) : null
    );

    const clockDisplay = React.createElement('div', { className: styles.clockDisplay, key: 'clockDisplay' },
      React.createElement('div', {
        className: `${styles.liveClock} ${this.state.isFastMode ? styles.fastMode : ''}`,
        onClick: this.toggleFastMode,
        title: this.state.isFastMode ? 'Fast Mode simulated clock active! Click to reset to normal local time.' : 'Click to activate simulated Fast Mode clock (for quick alarm testing).'
      },
        new Date(this.state.simulatedTime).toLocaleTimeString('en-US', {
          hour: '2-digit',
          minute: '2-digit',
          second: '2-digit',
          hour12: false
        })
      )
    );

    const navBar = React.createElement('div', { className: styles.navContainer, key: 'navBar' },
      React.createElement('button', {
        className: `${styles.navTab} ${activePage === 'create' ? styles.navTabActive : ''}`,
        onClick: () => this.setState({ activePage: 'create', status: 'idle', errorMessage: '' })
      }, composeIcon, ' Create Reminder'),
      React.createElement('button', {
        className: `${styles.navTab} ${activePage === 'current' ? styles.navTabActive : ''}`,
        onClick: () => this.setState({ activePage: 'current' })
      }, bellIcon, ' Active Alarms',
        activeRemindersCount > 0 ? React.createElement('span', { className: styles.navBadge }, activeRemindersCount) : null
      ),
      React.createElement('button', {
        className: `${styles.navTab} ${activePage === 'history' ? styles.navTabActive : ''}`,
        onClick: () => this.setState({ activePage: 'history' })
      }, historyIcon, ' History')
    );

    const renderHistoryItem = (item, isPending) => {
      return React.createElement('div', { className: styles.historyCard, key: item.id },
        React.createElement('div', { className: styles.cardRow },
          React.createElement('div', { className: styles.cardLeft },
            React.createElement('div', { className: styles.emailTitle }, item.subject),
            React.createElement('div', { className: styles.emailRecipient }, userIcon, item.to.join(', '))
          ),
          React.createElement('div', { className: styles.activeControls },
            isPending ? React.createElement('span', { className: `${styles.badge} ${styles.badgePending}` },
              React.createElement('span', { className: styles.dot }),
              this.getCountdownText(item.scheduledTime)
            ) : React.createElement('span', { className: `${styles.badge} ${item.status === 'Sent' ? styles.badgeSent : styles.badgeError}` },
              item.status === 'Sent' ? successIcon : errorIcon,
              item.status
            ),
            isPending ? React.createElement('button', {
              className: styles.triggerNowBtn,
              onClick: () => this.handleTriggerNow(item),
              title: 'Trigger Alarm Now'
            }, playIcon) : null,
            React.createElement('button', {
              className: styles.deleteBtn,
              onClick: () => this.handleDeleteRecord(item.id),
              title: 'Delete Reminder'
            }, trashIcon)
          )
        ),
        item.body ? React.createElement('div', { className: styles.bodySnippet }, item.body) : null,
        React.createElement('div', { className: styles.metaRow },
          React.createElement('span', null, clockIcon, ' Scheduled: ', item.scheduledTime !== 'Immediate' ? new Date(item.scheduledTime).toLocaleString() : 'Immediate'),
          React.createElement('span', null, 'Last Updated: ', item.timestamp)
        )
      );
    };

    const emptyState = (icon, title, desc) => React.createElement('div', { className: styles.emptyState },
      React.createElement('div', { className: styles.emptyIcon }, icon),
      React.createElement('span', null, title),
      React.createElement('p', null, desc)
    );

    const currentView = React.createElement('div', { key: 'currentView' },
      React.createElement('div', { className: styles.pageHeader },
        React.createElement('h3', null, 'Active Alarms (', pendingAlarms.length, ')')
      ),
      pendingAlarms.length > 0 
        ? React.createElement('div', { className: styles.historyList }, pendingAlarms.map(item => renderHistoryItem(item, true)))
        : emptyState(largeAlarmIcon, 'No Active Alarms', 'You have no pending alarms scheduled. Create one to get started!')
    );

    const historyItems = filteredHistory.filter(item => item.status !== 'Pending');

    const historyView = React.createElement('div', { key: 'historyView' },
      React.createElement('div', { className: styles.pageHeader },
        React.createElement('h3', null, 'Reminder History (', historyItems.length, ')'),
        React.createElement('div', { className: styles.listActions },
          React.createElement('input', {
            type: 'text',
            placeholder: 'Search history...',
            className: styles.searchBar,
            value: searchQuery,
            onChange: (e) => this.setState({ searchQuery: e.target.value })
          }),
          React.createElement('button', {
            className: styles.clearLogBtn,
            onClick: this.handleClearLogs,
            disabled: historyItems.length === 0
          }, trashIcon, ' Clear Logs')
        )
      ),
      historyItems.length > 0
        ? React.createElement('div', { className: styles.historyList }, historyItems.map(item => renderHistoryItem(item, false)))
        : emptyState(historyIcon, 'No History Found', 'No completed or failed reminders available.')
    );

    let activeContent;
    if (activePage === 'create') {
      activeContent = createView;
    } else if (activePage === 'current') {
      activeContent = currentView;
    } else {
      activeContent = historyView;
    }

    const mainContainer = React.createElement('div', { className: styles.container, key: 'container' },
      welcomeHeader,
      clockDisplay,
      navBar,
      activeContent,
      alarmModalOverlay
    );

    return React.createElement('section', {
      className: `${styles.reminder}`
    }, mainContainer);
  }
}
