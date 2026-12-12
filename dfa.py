def run_dfa(transitions, start_state, accept_states, text):
    state = start_state
    for ch in text:
        if (state, ch) not in transitions:
            return False
        state = transitions[(state, ch)]
    return state in accept_states


if __name__ == "__main__":
    transitions = {
        ("q0", "0"): "q1",
        ("q0", "1"): "q0",
        ("q1", "0"): "q1",
        ("q1", "1"): "q2",
        ("q2", "0"): "q1",
        ("q2", "1"): "q0",
    }
    print("1101 ->", run_dfa(transitions, "q0", {"q2"}, "1101"))  # True
    print("1100 ->", run_dfa(transitions, "q0", {"q2"}, "1100"))  # False