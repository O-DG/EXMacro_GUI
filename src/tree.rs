//! 중첩된 블록 목록의 위치 계산과 편집

use crate::model::{Action, Macro, Step};

/// 블록 하나의 위치(또는 그 앞의 삽입 지점)
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default)]
pub struct Loc {
    /// 바깥 블록들: (순번, 하위 목록 번호)
    pub parents: Vec<(usize, usize)>,
    pub index: usize,
}

impl Loc {
    pub fn top(index: usize) -> Self {
        Loc { parents: vec![], index }
    }
    pub fn child(&self, slot: usize, index: usize) -> Self {
        let mut parents = self.parents.clone();
        parents.push((self.index, slot));
        Loc { parents, index }
    }
    pub fn at(&self, index: usize) -> Self {
        Loc { parents: self.parents.clone(), index }
    }
    pub fn next(&self) -> Self {
        self.at(self.index + 1)
    }
    /// 검사 결과의 경로를 위치로 바꾼다. 매크로 전체에 대한 지적이면 `None`.
    pub fn from_path(p: &[(usize, usize)]) -> Option<Self> {
        let (last, rest) = p.split_last()?;
        Some(Loc { parents: rest.to_vec(), index: last.0 })
    }
    /// `self`가 `outer` 블록 자신이거나 그 안에 있는가?
    pub fn is_inside(&self, outer: &Loc) -> bool {
        let d = outer.parents.len();
        if self.parents.len() == d {
            return self == outer;
        }
        self.parents.len() > d && self.parents[..d] == outer.parents[..] && self.parents[d].0 == outer.index
    }
}

pub fn list_mut<'a>(root: &'a mut Vec<Step>, parents: &[(usize, usize)]) -> Option<&'a mut Vec<Step>> {
    parents.iter().try_fold(root, |list, &(i, slot)| list.get_mut(i)?.action.body_mut(slot))
}

pub fn get_mut<'a>(root: &'a mut Vec<Step>, loc: &Loc) -> Option<&'a mut Step> {
    list_mut(root, &loc.parents)?.get_mut(loc.index)
}

pub fn get<'a>(root: &'a [Step], loc: &Loc) -> Option<&'a Step> {
    let mut list = root;
    for &(i, slot) in &loc.parents {
        list = list.get(i)?.action.bodies().get(slot)?.1;
    }
    list.get(loc.index)
}

pub fn insert(root: &mut Vec<Step>, loc: &Loc, step: Step) -> Option<Loc> {
    let list = list_mut(root, &loc.parents)?;
    let index = loc.index.min(list.len());
    list.insert(index, step);
    Some(loc.at(index))
}

pub fn remove(root: &mut Vec<Step>, loc: &Loc) -> Option<Step> {
    let list = list_mut(root, &loc.parents)?;
    (loc.index < list.len()).then(|| list.remove(loc.index))
}

pub fn duplicate(root: &mut Vec<Step>, loc: &Loc) -> Option<Loc> {
    let s = get(root, loc)?.clone();
    insert(root, &loc.next(), s)
}

/// `from` 블록을 삽입 지점 `to`로 옮기고 새 위치를 돌려준다. 자기 자신 안으로는 옮기지 않는다.
pub fn move_to(root: &mut Vec<Step>, from: &Loc, to: &Loc) -> Option<Loc> {
    if to.parents.len() > from.parents.len() && to.is_inside(from) {
        return None;
    }
    let step = remove(root, from)?;
    // 앞의 블록이 빠지면서 당겨진 만큼 목적지를 고친다.
    let mut to = to.clone();
    let d = from.parents.len();
    if to.parents == from.parents {
        if to.index > from.index {
            to.index -= 1;
        }
    } else if to.parents.len() > d && to.parents[..d] == from.parents[..] && to.parents[d].0 > from.index {
        to.parents[d].0 -= 1;
    }
    insert(root, &to, step)
}

/// 한 칸 위(-1)나 아래(+1)로 옮긴다.
pub fn nudge(root: &mut Vec<Step>, loc: &Loc, up: bool) -> Option<Loc> {
    let len = list_mut(root, &loc.parents)?.len();
    let to = if up { loc.at(loc.index.checked_sub(1)?) } else { loc.at(loc.index + 2) };
    (to.index <= len).then(|| move_to(root, loc, &to))?
}

/// 실행할 블록을 안쪽 블록까지 차례로 본다.
pub fn walk<'a>(steps: &'a [Step], f: &mut impl FnMut(&'a Action)) {
    for s in steps.iter().filter(|s| s.enabled) {
        f(&s.action);
        s.action.bodies().into_iter().for_each(|(_, b)| walk(b, f));
    }
}

/// `from`번째 매크로들과, 거기서 '다른 매크로 실행'으로 이어지는 매크로들의 순번
pub fn reach(macros: &[Macro], from: &[usize]) -> Vec<usize> {
    let mut list: Vec<usize> = vec![];
    let mut next: Vec<usize> = from.iter().rev().copied().filter(|&i| i < macros.len()).collect();
    while let Some(i) = next.pop() {
        if list.contains(&i) {
            continue;
        }
        list.push(i);
        walk(&macros[i].steps, &mut |a| {
            if let Action::RunMacro { name } = a {
                next.extend(macros.iter().position(|m| m.name.trim() == name.trim()));
            }
        });
    }
    list
}

/// 안쪽 블록까지 차례로 고친다.
pub fn walk_mut(steps: &mut [Step], f: &mut impl FnMut(&mut Action)) {
    for s in steps {
        f(&mut s.action);
        for slot in 0..s.action.bodies().len() {
            if let Some(b) = s.action.body_mut(slot) {
                walk_mut(b, f);
            }
        }
    }
}

/// `loc`보다 먼저 실행되는 블록들
pub fn before(root: &[Step], loc: &Loc) -> Vec<Step> {
    let (mut list, mut out) = (root, vec![]);
    for &(i, slot) in &loc.parents {
        out.extend_from_slice(&list[..i.min(list.len())]);
        let Some(body) = list.get(i).and_then(|s| s.action.bodies().get(slot).map(|b| b.1)) else { return out };
        list = body;
    }
    out.extend_from_slice(&list[..loc.index.min(list.len())]);
    out
}

/// 행마다 되풀이하는 블록 안이면 그 블록의 바로 뒤. 열 전체를 채우는 블록을 넣을 자리다.
pub fn outside_rows(root: &[Step], loc: &Loc) -> Loc {
    let outer = |d: usize| Loc { parents: loc.parents[..d].to_vec(), index: loc.parents[d].0 };
    let by_row = |l: &Loc| matches!(get(root, l).map(|s| &s.action), Some(Action::ForEachRow { .. }));
    (0..loc.parents.len()).map(outer).find(by_row).map_or_else(|| loc.clone(), |l| l.next())
}

/// 새 블록을 넣은 다음의 삽입 지점: 묶음 블록이면 그 안, 아니면 바로 뒤
pub fn cursor_after(root: &[Step], loc: &Loc) -> Loc {
    match get(root, loc).map(|s| &s.action) {
        Some(Action::ForEachRow { body, .. } | Action::ForEachSheet { body, .. } | Action::Repeat { body, .. })
            if body.is_empty() =>
        {
            loc.child(0, 0)
        }
        Some(Action::If { then, .. }) if then.is_empty() => loc.child(0, 0),
        _ => loc.next(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::Value;

    fn note(s: &str) -> Step {
        Action::Note { text: s.into() }.into()
    }
    fn rep(body: Vec<Step>) -> Step {
        Action::Repeat { count: Value::num("1"), var: String::new(), body }.into()
    }
    fn show(v: &[Step]) -> String {
        v.iter()
            .map(|s| match &s.action {
                Action::Note { text } => text.clone(),
                a => format!("[{}]", show(a.bodies()[0].1)),
            })
            .collect()
    }

    #[test]
    fn finds_what_runs_before_and_where_to_leave_a_row_loop() {
        let rows = |body| Action::ForEachRow { sheet: Default::default(), start_row: 2, key_column: "A".into(), bottom_up: false, body }.into();
        let v = vec![note("a"), rep(vec![note("b"), rows(vec![note("c"), note("d")]), note("e")]), note("f")];
        let inner = Loc::top(1).child(0, 1).child(0, 1);
        assert_eq!(show(&before(&v, &inner)), "abc");
        assert_eq!(show(&before(&v, &Loc::top(2))), "a[b[cd]e]");
        assert_eq!(outside_rows(&v, &inner), Loc::top(1).child(0, 2));
        assert_eq!(outside_rows(&v, &Loc::top(1).child(0, 1)), Loc::top(1).child(0, 1), "되풀이 블록의 바로 앞은 바깥이다");
    }

    #[test]
    fn moves() {
        let base = || vec![note("a"), rep(vec![note("b"), note("c")]), note("d")];
        let in_rep = |i| Loc::top(1).child(0, i);
        let run = |from: Loc, to: Loc| {
            let mut v = base();
            let r = move_to(&mut v, &from, &to);
            if let Some(l) = &r {
                assert!(get(&v, l).is_some());
            }
            show(&v)
        };
        assert_eq!(run(Loc::top(0), Loc::top(3)), "[bc]da");
        assert_eq!(run(Loc::top(0), in_rep(1)), "[bac]d");
        assert_eq!(run(Loc::top(2), in_rep(2)), "a[bcd]");
        assert_eq!(run(in_rep(0), Loc::top(0)), "ba[c]d");
        assert_eq!(run(Loc::top(1), in_rep(0)), "a[bc]d");
        assert_eq!(run(Loc::top(1), Loc::top(1)), "a[bc]d");
    }

    #[test]
    fn nudge_and_duplicate() {
        let mut v = vec![note("a"), note("b")];
        assert_eq!(nudge(&mut v, &Loc::top(0), true), None);
        assert_eq!(nudge(&mut v, &Loc::top(0), false), Some(Loc::top(1)));
        assert_eq!(show(&v), "ba");
        assert_eq!(nudge(&mut v, &Loc::top(1), false), None);
        assert_eq!(duplicate(&mut v, &Loc::top(0)), Some(Loc::top(1)));
        assert_eq!(show(&v), "bba");
        assert!(Loc::top(1).child(0, 2).is_inside(&Loc::top(1)));
        assert!(!Loc::top(2).is_inside(&Loc::top(1)));
    }
}
