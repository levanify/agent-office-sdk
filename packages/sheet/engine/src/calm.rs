use std::collections::HashSet;

use crate::engine::Engine;
use crate::rounds::gap;
use crate::scalar::Scalar;
use crate::store::{DONE, WAITING};

#[derive(Default)]
pub struct Calm {
    pub enough: f64,
    pub before: Vec<(u32, Scalar)>,
    pub asked: HashSet<u32>,
    pub told: Vec<(u32, Scalar)>,
}
struct Beside {
    id: u32,
    was: Scalar,
    now: Scalar,
    is_ours: bool,
}

impl Engine {
    pub fn is_calm_wanted(&self) -> bool {
        !self.change.is_open && self.calm.enough > 0.0
    }
    fn beside_circle(&self, all: &HashSet<u32>, told: Vec<(u32, Scalar)>) -> Vec<Beside> {
        let owner_in = |id: u32| self.owner(id).filter(|owner| all.contains(owner));
        let shown = self.saved.iter().filter(|(id, _)| !all.contains(id)).filter_map(|(&id, &was)| {
            let is_ours = !self.calm.asked.contains(&owner_in(id)?);
            Some(Beside { id, was, now: self.store.value(id), is_ours })
        });
        let told = told.into_iter().filter(|(id, _)| !all.contains(id)).map(|(id, now)| Beside {
            id,
            was: self.store.value(id),
            now,
            is_ours: false,
        });
        shown.chain(told).collect()
    }
    pub fn stays_calm(&mut self, members: &[u32]) -> Option<f64> {
        let before = std::mem::take(&mut self.calm.before);
        let told = std::mem::take(&mut self.calm.told);
        if !self.is_calm_wanted() || before.len() != members.len() {
            return None;
        }
        let (head, closing) = (*members.first()?, self.closing?);
        let all: HashSet<u32> = members.iter().copied().collect();
        let lists: Vec<u32> =
            members.iter().copied().filter(|id| self.owns(*id) > 0 && !self.calm.asked.contains(id)).collect();
        if lists.iter().any(|&id| self.followers(id).is_none()) {
            return None;
        }
        let before: Vec<(u32, Scalar)> =
            before.into_iter().map(|(id, was)| (id, self.saved.get(&id).copied().unwrap_or(was))).collect();
        let beside = self.beside_circle(&all, told);
        if before.iter().any(|&(_, was)| was == Scalar::Null) {
            return None;
        }
        let of_members = before
            .iter()
            .map(|&(id, was)| gap(if id == head { closing } else { self.store.value(id) }, was))
            .fold(0.0, f64::max);
        let residual = beside.iter().map(|its| gap(its.now, its.was)).fold(of_members, f64::max);
        if residual >= self.calm.enough {
            return None;
        }
        for (id, was) in before {
            self.saved.remove(&id);
            self.calm.asked.remove(&id);
            self.store.set_value(id, was);
        }
        for its in beside {
            self.store.set_value(its.id, its.was);
            if !its.is_ours {
                self.keep(its.id, its.now);
                if self.store.step(its.id) == WAITING {
                    self.store.set_step(its.id, DONE);
                }
            }
        }
        for id in lists {
            if let Some(block) = self.list_shown(id) {
                self.spread_list(id, &block);
            }
        }
        Some(residual)
    }
}
