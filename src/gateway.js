// Talks to the GAS runtime.
class GasGateway {
  #run(name, ...args) {
    return new Promise((resolve, reject) => {
      google.script.run
        .withSuccessHandler(resolve)
        .withFailureHandler(reject)[name](...args);
    });
  }

  addTransaction(transaction) { return this.#run("addTransaction", transaction); }
  addBankHistory(text) { return this.#run("addBankHistory", text); }
  addPaypayHistory(text) { return this.#run("addPaypayHistory", text); }
  getKnowledge() { return this.#run("getKnowledge"); }
}

// Imitates GasGateway for local development. Nothing is written anywhere.
class FakeGateway {
  addTransaction(transaction) {
    console.log("addTransaction", transaction);
    return new Promise((resolve) => setTimeout(() => resolve(transaction), 1500));
  }

  addBankHistory(text) {
    console.log("addBankHistory", text);
    return new Promise((resolve) => setTimeout(() => resolve({ added: 3, skipped: 0 }), 1500));
  }

  addPaypayHistory(text) {
    console.log("addPaypayHistory", text);
    return new Promise((resolve) => setTimeout(() => resolve({ added: 2, skipped: 1, ignored: 1 }), 1500));
  }
  getKnowledge() {
    const knowledge = {
      transportationFees: [
        { onewayFee: 200, stationA: "A", stationB: "B" },
        { onewayFee: 300, stationA: "C", stationB: "D" },
      ],
    };
    return new Promise((resolve) => setTimeout(() => resolve(knowledge), 1500));
  }
}

function createGateway() {
  const onGas = typeof google !== "undefined" && google.script && google.script.run;
  if (onGas) {
    return new GasGateway();
  } else {
    console.log("Fake gateway launching");
    return new FakeGateway();
  }
}
