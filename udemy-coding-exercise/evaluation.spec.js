describe('変数 (let) の使い方', function () {
  let outputs;

  beforeEach(function () {
    outputs = [];
    spyOn(console, 'log').and.callFake(function (...args) {
      outputs.push(args.join(' '));
    });
    myFunction1();
  });

  it('問題1. 変数 x に 10 を代入する', function () {
    expect(outputs[0])
      .withContext('最初に出力された値が 10 ではありません。let x = 10; のように代入できているか確かめてください')
      .toBe('10');
  });

  it('問題2. 変数 x を 2 回出力する', function () {
    expect(outputs)
      .withContext('console.log(x) を 2 回書いてください')
      .toEqual(['10', '10']);
  });
});
