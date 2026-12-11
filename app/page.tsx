import Image from "next/image";
import Dummy from "./components/Dummy";

export default function Home() {
  return (
    <div className="flex flex-col space-y-10 p-5">
      <h1 className="text-3xl font-bold underline">Dummy Data Maker</h1>
      <Dummy />
    </div>
  );
}
