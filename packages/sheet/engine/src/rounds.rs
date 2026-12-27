use std::collections::HashSet;

use crate::engine::{Engine, Next};
use crate::scalar::{Scalar, Stop};
use crate::store::{DONE, UNSURE, WAITING};

const NEGLIGIBLE: f64 = 1e-13;

pub struct Solved {
    pub rounds: u32,
    pub residual: f64,
}
struct ListsIn {
    owners: Vec<u32>,
    beside: Vec<(u32, Scalar)>,
}
pub enum Rounds {
    Solved(Solved),
    Waits,
    NotOurs,
}

pub fn gap(now: Scalar, was: Scalar) -> f64 {
    match (now, was) {
        (Scalar::Number(now), Scalar::Number(was)) => (now - was).abs(),
        (Scalar::Number(now), Scalar::Null) => now.abs(),
        (now, was) if now == was => 0.0,
        _ => f64::INFINITY,
    }
}
fn still(now: Scalar, was: Scalar) -> bool {
    match (now, was) {
        (Scalar::Number(now), Scalar::Number(was)) => {
            now == was || (now - was).abs() <= NEGLIGIBLE * now.abs().max(was.abs())
        }
        (now, was) => now == was,
    }
}

impl Engine {
    pub fn go_rounds(&mut self, members: &mut Vec<u32>) -> Rounds {
        if !self.change.is_open || self.change.round > 0 || self.change.most_rounds == 0 {
            return Rounds::NotOurs;
        }
        let is_plain = |id: &u32| {
            let shape = &self.shapes[self.store.shape(*id) as usize];
            shape.ours && !self.change.must.contains(id) && self.store.marks(*id) & UNSURE == 0
        };
        if !members.iter().all(is_plain) {
            return Rounds::NotOurs;
        }
        let Some(lists) = self.lists_in(members) else {
            return Rounds::NotOurs;
        };
        let before: Vec<Scalar> = members.iter().map(|&id| self.store.value(id)).collect();
        let known: Vec<(u32, Scalar)> =
            members.iter().copied().zip(before).chain(lists.beside.iter().copied()).collect();
        let unsure = self.unsure.len();
        let found = self.first_round(members);
        let solved = match found {
            Some(order) => {
                *members = order;
                self.rounds_of(members, &known, &lists)
            }
            None => Rounds::NotOurs,
        };
        if !matches!(solved, Rounds::Solved(_)) {
            for id in self.unsure.split_off(unsure) {
                self.store.clear_mark(id, UNSURE);
            }
            for &(id, was) in &known {
                self.store.set_value(id, was);
                self.store.set_step(id, DONE);
            }
        }
        solved
    }
    fn lists_in(&self, members: &[u32]) -> Option<ListsIn> {
        let mut found = ListsIn { owners: Vec::new(), beside: Vec::new() };
        let mut all = None;
        for &id in members.iter().filter(|&&id| self.owns(id) > 0) {
            let all: &HashSet<u32> = all.get_or_insert_with(|| members.iter().copied().collect());
            let followers = self.followers(id)?;
            let beside = followers.into_iter().filter(|its| !all.contains(its));
            found
                .beside
                .extend(beside.map(|its| (its, self.saved.get(&its).copied().unwrap_or(self.store.value(its)))));
            found.owners.push(id);
        }
        Some(found)
    }
    fn first_round(&mut self, members: &[u32]) -> Option<Vec<u32>> {
        for &id in members {
            self.store.set_step(id, WAITING);
        }
        let (deep, joined) = (self.path_length(), self.joined_length());
        self.enter(*members.first()?);
        while self.path_length() > deep {
            let is_worked = matches!(self.next(), Next::Worked);
            if is_worked && self.circle.is_empty() {
                continue;
            }
            let mut circle = std::mem::take(&mut self.circle);
            circle.reverse();
            let all: HashSet<u32> = members.iter().copied().collect();
            let is_whole = circle.len() == members.len() && circle.iter().all(|id| all.contains(id));
            if is_worked && is_whole && self.path_length() == deep {
                self.store.set_value(*circle.last()?, self.closing?);
                return Some(circle);
            }
            self.leave(deep, joined);
            return None;
        }
        self.leave(deep, joined);
        None
    }
    fn rounds_of(&mut self, members: &[u32], known: &[(u32, Scalar)], lists: &ListsIn) -> Rounds {
        let was: std::collections::HashMap<u32, Scalar> = known.iter().copied().collect();
        let seen: Vec<u32> = members.iter().copied().chain(lists.beside.iter().map(|&(id, _)| id)).collect();
        let first: Vec<Scalar> = seen.iter().map(|id| was[id]).collect();
        let (most, enough) = (self.change.most_rounds, self.change.enough);
        let mut last = first.clone();
        let mut rounds = 1;
        let mut residual = if lists.owners.is_empty() { self.moved_from(&seen, &last) } else { f64::INFINITY };
        self.hold(members, true);
        while rounds < most && residual >= enough {
            for (at, &id) in seen.iter().enumerate() {
                last[at] = self.store.value(id);
            }
            for &id in members {
                if let Err(rounds) = self.once_more(id) {
                    self.hold(members, false);
                    return rounds;
                }
            }
            residual = self.moved_from(&seen, &last);
            rounds += 1;
        }
        self.hold(members, false);
        if seen.iter().zip(&first).all(|(&id, &was)| still(self.store.value(id), was)) {
            for (&id, &was) in seen.iter().zip(&first) {
                self.store.set_value(id, was);
            }
        }
        for &owner in &lists.owners {
            let Some(block) = self.list_shown(owner) else { continue };
            for &(id, was) in &lists.beside {
                if self.owner(id) == Some(owner) {
                    self.store.set_value(id, was);
                }
            }
            self.spread_list(owner, &block);
        }
        Rounds::Solved(Solved { rounds, residual })
    }
    fn moved_from(&self, members: &[u32], last: &[Scalar]) -> f64 {
        members.iter().zip(last).map(|(&id, &was)| gap(self.store.value(id), was)).fold(0.0, f64::max)
    }
    fn once_more(&mut self, id: u32) -> Result<(), Rounds> {
        loop {
            match self.work_held(id) {
                Ok(value) => {
                    self.store.set_value(id, value);
                    if let Some(list) = self.lists.made.take() {
                        self.show_list(id, &list, false);
                    }
                }
                Err(Stop::Fail(failure)) => self.store.set_value(id, Scalar::Failure(failure)),
                Err(Stop::Later | Stop::Many | Stop::Instead | Stop::Late) => return Err(Rounds::NotOurs),
                Err(Stop::Need) => {
                    if self.work_needs() {
                        continue;
                    }
                    return Err(Rounds::Waits);
                }
            }
            return if self.is_unsure() { Err(Rounds::NotOurs) } else { Ok(()) };
        }
    }
}
