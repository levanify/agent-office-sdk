const EMPTY: u32 = u32::MAX;

#[derive(Default)]
pub struct Places {
    tiles: Vec<Option<Box<[u32; 256]>>>,
}

impl Places {
    pub fn get(&self, id: u32) -> Option<u32> {
        let tile = self.tiles.get((id >> 8) as usize)?.as_ref()?;
        Some(tile[(id & 255) as usize]).filter(|&place| place != EMPTY)
    }
    pub fn insert(&mut self, id: u32, place: u32) {
        let at = (id >> 8) as usize;
        if self.tiles.len() <= at {
            self.tiles.resize_with(at + 1, || None);
        }
        self.tiles[at].get_or_insert_with(|| Box::new([EMPTY; 256]))[(id & 255) as usize] = place;
    }
    pub fn remove(&mut self, id: u32) {
        if let Some(Some(tile)) = self.tiles.get_mut((id >> 8) as usize) {
            tile[(id & 255) as usize] = EMPTY;
        }
    }
    pub fn clear(&mut self) {
        self.tiles = Vec::new();
    }
}
