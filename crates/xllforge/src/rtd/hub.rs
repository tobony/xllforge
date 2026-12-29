//! Topics, their latest values, and what Excel has not fetched yet. Contains no unsafe code
//! and knows nothing about COM.
//!
//! No lock is held while code of the add-in's author runs or while Windows or Excel is called,
//! except for posting a message.

use std::collections::HashMap;
use std::sync::{Arc, Condvar, Mutex, PoisonError};
use std::thread::JoinHandle;
use std::time::{Duration, Instant};

use super::{lock, Publisher, RtdSource, Subscription};
use crate::boundary::{catch, guard};
use crate::{errors, IntoXl, XlError, XlFailure, XlValue};

/// What a topic shows.
pub(super) type Value = Result<XlValue, XlFailure>;

/// Reduces a value to what one topic can hold.
pub(super) fn single_value(value: impl IntoXl) -> Value {
    let value = value.into_result()?;
    if let Some(failure) = value.unreturnable() {
        return Err(failure);
    }
    match value {
        XlValue::Multi(_) => Err("real-time data is one value, not an array".into()),
        value => Ok(value),
    }
}

/// One combination of texts that cells ask for.
pub(super) struct Topic {
    /// Given by Excel.
    number: i32,
    strings: Vec<String>,
    data: Mutex<Data>,
    disconnected: Condvar,
}

struct Data {
    connected: bool,
    /// `false` until Excel has got the first value as the result of connecting.
    announced: bool,
    /// Whether the topic is in the list of changes.
    dirty: bool,
    value: Option<Value>,
}

impl Topic {
    fn new(number: i32, strings: Vec<String>) -> Arc<Self> {
        Arc::new(Self {
            number,
            strings,
            data: Mutex::new(Data {
                connected: true,
                announced: false,
                dirty: false,
                value: None,
            }),
            disconnected: Condvar::new(),
        })
    }

    pub fn strings(&self) -> &[String] {
        &self.strings
    }

    pub fn is_connected(&self) -> bool {
        lock(&self.data).connected
    }

    pub fn wait(&self, time: Duration) -> bool {
        let waiting = |data: &mut Data| data.connected;
        let result = self
            .disconnected
            .wait_timeout_while(lock(&self.data), time, waiting);
        !result.unwrap_or_else(PoisonError::into_inner).0.connected
    }

    fn disconnect(&self) {
        lock(&self.data).connected = false;
        self.disconnected.notify_all();
    }
}

struct Live {
    topic: Arc<Topic>,
    subscription: Subscription,
}

#[derive(Default)]
struct State {
    topics: HashMap<i32, Live>,
    numbers: HashMap<Vec<String>, i32>,
    dirty: Vec<Arc<Topic>>,
    /// Excel has been told about changes and has not fetched them yet.
    notified: bool,
}

pub(super) struct Hub {
    sources: Vec<RtdSource>,
    /// Asks the main thread to tell Excel about changes. Returns whether it worked.
    post: fn() -> bool,
    state: Mutex<State>,
    threads: Mutex<Vec<JoinHandle<()>>>,
    users: Arc<()>,
}

impl Hub {
    pub fn new(sources: Vec<RtdSource>, post: fn() -> bool) -> Arc<Self> {
        Arc::new(Self {
            sources,
            post,
            state: Mutex::default(),
            threads: Mutex::default(),
            users: Arc::default(),
        })
    }

    /// Without sources, it only stands in for the hub of an add-in that was closed.
    pub fn is_closed(&self) -> bool {
        self.sources.is_empty()
    }

    pub fn has_source(&self, name: &str) -> bool {
        self.sources.iter().any(|s| s.name == name)
    }

    /// Connects a topic, whose first text is the name of the source, and returns its first
    /// value.
    pub fn connect(self: &Arc<Self>, number: i32, strings: Vec<String>) -> Value {
        self.disconnect(number);
        let topic = Topic::new(number, strings);
        let source = topic.strings.first();
        let source = source.and_then(|name| self.sources.iter().find(|s| s.name == name));
        let result = match source {
            Some(source) => {
                let publisher = Publisher {
                    hub: Arc::clone(self),
                    topic: Arc::clone(&topic),
                    _user: Arc::clone(&self.users),
                };
                // Known before connecting, for values that arrive from other threads.
                self.insert(&topic, Subscription::default());
                catch(
                    || (source.connect)(&topic.strings[1..], publisher),
                    errors::panic_message,
                )
                .unwrap_or_else(|message| Err(message.into()))
            }
            None => Err("the add-in has no real-time data source of this name".into()),
        };
        let (subscription, failure) = match result {
            Ok(subscription) => (subscription, None),
            Err(failure) => (Subscription::default(), Some(failure)),
        };
        self.insert(&topic, subscription);
        let mut data = lock(&topic.data);
        data.announced = true;
        if let Some(failure) = failure {
            data.value = Some(Err(failure));
        }
        data.value.clone().unwrap_or_else(|| Err(waiting()))
    }

    fn insert(&self, topic: &Arc<Topic>, subscription: Subscription) {
        let mut state = lock(&self.state);
        state.numbers.insert(topic.strings.clone(), topic.number);
        let live = Live {
            topic: Arc::clone(topic),
            subscription,
        };
        let old = state.topics.insert(topic.number, live);
        drop(state);
        drop(old);
    }

    pub fn disconnect(&self, number: i32) {
        let live = {
            let mut state = lock(&self.state);
            let live = state.topics.remove(&number);
            if let Some(live) = &live {
                if state.numbers.get(&live.topic.strings) == Some(&number) {
                    state.numbers.remove(&live.topic.strings);
                }
            }
            live
        };
        if let Some(live) = live {
            end(live);
        }
    }

    /// The numbers and texts of all topics.
    pub fn topics(&self) -> Vec<(i32, Vec<String>)> {
        let state = lock(&self.state);
        let topics = state.topics.iter();
        topics
            .map(|(number, live)| (*number, live.topic.strings.clone()))
            .collect()
    }

    /// Takes over topics that Excel has connected before, when there was another hub.
    pub fn adopt(self: &Arc<Self>, topics: Vec<(i32, Vec<String>)>) {
        for (number, strings) in topics {
            let _ = self.connect(number, strings);
            let topic = lock(&self.state)
                .topics
                .get(&number)
                .map(|live| Arc::clone(&live.topic));
            if let Some(topic) = topic {
                // Excel still shows the value from before.
                if !std::mem::replace(&mut lock(&topic.data).dirty, true) {
                    self.add_change(topic);
                }
            }
        }
    }

    pub fn disconnect_all(&self) {
        let state = std::mem::take(&mut *lock(&self.state));
        // First all of them, so that their threads end at the same time.
        for live in state.topics.values() {
            live.topic.disconnect();
        }
        state.topics.into_values().for_each(end);
    }

    pub fn set(&self, topic: &Arc<Topic>, value: Value) {
        {
            let mut data = lock(&topic.data);
            if !data.connected || data.value.as_ref() == Some(&value) {
                return;
            }
            data.value = Some(value);
            if !data.announced || data.dirty {
                return;
            }
            data.dirty = true;
        }
        self.add_change(Arc::clone(topic));
    }

    fn add_change(&self, topic: Arc<Topic>) {
        let mut state = lock(&self.state);
        state.dirty.push(topic);
        if !state.notified {
            // If it fails, the next change tries again.
            state.notified = (self.post)();
        }
    }

    /// Whether Excel should be told about changes.
    pub fn has_news(&self) -> bool {
        lock(&self.state).notified
    }

    /// The latest value of each topic that has changed since the last time.
    pub fn refresh(&self) -> Vec<(i32, Value)> {
        let dirty = {
            let mut state = lock(&self.state);
            state.notified = false;
            std::mem::take(&mut state.dirty)
        };
        let fetch = |topic: Arc<Topic>| {
            let mut data = lock(&topic.data);
            data.dirty = false;
            let value = || data.value.clone().unwrap_or_else(|| Err(waiting()));
            data.connected.then(|| (topic.number, value()))
        };
        dirty.into_iter().filter_map(fetch).collect()
    }

    /// Adds the reason to an error that Excel returned for a topic.
    pub fn explain(&self, source: &str, topic: &[&str], error: XlError) -> XlFailure {
        let strings: Vec<String> = std::iter::once(source)
            .chain(topic.iter().copied())
            .map(String::from)
            .collect();
        let state = lock(&self.state);
        let number = state.numbers.get(&strings);
        let Some(live) = number.and_then(|number| state.topics.get(number)) else {
            return XlFailure::new(error, "Excel has not connected the real-time data");
        };
        let failure = match &lock(&live.topic.data).value {
            Some(Err(failure)) if failure.error() == error => failure.clone(),
            None => waiting(),
            _ => error.into(),
        };
        failure
    }

    pub fn spawn(
        &self,
        publisher: Publisher,
        work: Box<dyn FnOnce(Publisher) + Send>,
    ) -> Result<(), XlFailure> {
        let run = move || {
            let last = publisher.clone();
            if let Err(message) = catch(|| work(publisher), errors::panic_message) {
                guard(|| last.set(Err::<XlValue, XlFailure>(message.into())));
            }
        };
        let thread = std::thread::Builder::new()
            .name("xllforge rtd".into())
            .spawn(run)
            .map_err(|e| XlFailure::from(format!("cannot start a thread: {e}")))?;
        let mut threads = lock(&self.threads);
        threads.retain(|thread| !thread.is_finished());
        threads.push(thread);
        Ok(())
    }

    /// Waits until no thread can use the topics any more. Returns whether that is so.
    pub fn wait_for_threads(&self, timeout: Duration) -> bool {
        let end = Instant::now() + timeout;
        let running = || {
            Arc::strong_count(&self.users) > 1
                || lock(&self.threads).iter().any(|t| !t.is_finished())
        };
        while running() {
            if Instant::now() >= end {
                return false;
            }
            std::thread::sleep(Duration::from_millis(5));
        }
        let threads = std::mem::take(&mut *lock(&self.threads));
        for thread in threads {
            let _ = thread.join();
        }
        true
    }
}

fn waiting() -> XlFailure {
    XlFailure::new(XlError::NA, "waiting for the first value")
}

fn end(live: Live) {
    live.topic.disconnect();
    // Runs code of the author.
    guard(|| drop(live.subscription));
}

#[cfg(test)]
mod tests;
