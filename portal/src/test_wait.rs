//! Shared wall-clock budget for observing asynchronous test work.
use std::time::{Duration, Instant};

pub const LIMIT: Duration = Duration::from_secs(120);
pub const POLL: Duration = Duration::from_millis(20);

pub struct Wait {
    started: Instant,
    deadline: Instant,
    description: String,
}

impl Wait {
    pub fn new(description: impl Into<String>) -> Self {
        let started = Instant::now();
        Self {
            started,
            deadline: started + LIMIT,
            description: description.into(),
        }
    }

    pub fn check(&self) {
        assert!(
            Instant::now() < self.deadline,
            "timed out waiting for {} after {:?}",
            self.description,
            self.started.elapsed()
        );
    }

    pub async fn poll(&self) {
        self.check();
        tokio::time::sleep(POLL).await;
    }
}

#[allow(dead_code)]
pub async fn until<T>(description: &str, future: impl std::future::Future<Output = T>) -> T {
    let wait = Wait::new(description);
    tokio::pin!(future);
    loop {
        tokio::select! {
            result = &mut future => return result,
            _ = wait.poll() => {}
        }
    }
}
