
const incrementValue = (value: string | number, increment: number) => {
  const stringValue = String(value);

  // Prioritize numbers immediately after "+"
  const plusMatch = stringValue.match(/\+(\d+)/);

  // Otherwise, find the first number
  const match = plusMatch || stringValue.match(/\d+/);

  if (match && match.index !== undefined) {
    const originalNumber = plusMatch ? plusMatch[1] : match[0];

    const newNumber = String(
      Number(originalNumber) + increment
    ).padStart(originalNumber.length, "0");

    const numberStart = plusMatch
      ? match.index + 1
      : match.index;

    return (
      stringValue.slice(0, numberStart) +
      newNumber +
      stringValue.slice(numberStart + originalNumber.length)
    );
  }

  return `${stringValue}${increment}`;
};

export { incrementValue };
