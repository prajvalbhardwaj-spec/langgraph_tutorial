# backend.py

from langgraph.graph import StateGraph, START
from typing import TypedDict, Annotated
from langchain_core.messages import BaseMessage, HumanMessage
from langchain_openai import ChatOpenAI
from langgraph.checkpoint.memory import MemorySaver
from langgraph.graph.message import add_messages
from langgraph.prebuilt import ToolNode, tools_condition
from langchain_core.tools import tool
from langgraph.types import interrupt, Command
from dotenv import load_dotenv
import requests

load_dotenv()

# -------------------
# 1. LLM
# -------------------
llm = ChatOpenAI(model="gpt-4.1")

# -------------------
# 2. Tools
# -------------------
@tool
def get_stock_price(symbol: str) -> dict:
    """
    Fetch latest stock price for a given symbol (e.g. 'AAPL', 'TSLA')
    using Alpha Vantage with API key in the URL.
    """
    url = (
        "https://www.alphavantage.co/query"
        f"?function=GLOBAL_QUOTE&symbol={symbol}&apikey=C9PE94QUEW9VWGFM"
    )
    r = requests.get(url)
    return r.json()

@tool
def python_repl(code: str) -> dict:
    """
    Execute Python code and return the result.
    Use this for calculations, data processing, or any Python computation.
    The code should assign the final result to a variable named 'result'.
    """
    local_vars = {}
    decision = interrupt("Do you want to execute code? (yes/no)")

    if isinstance(decision, str) and decision.lower() == "yes":
        try:
            exec(code, {}, local_vars)
            result = local_vars.get("result", "No 'result' variable found in code.")
            return {"output": result}
        except Exception as e:
            return {"error": str(e)}
    else:
        return {"message": "Code execution was declined by human."}


@tool
def purchase_stock(symbol: str, quantity: int) -> dict:
    """
    Simulate purchasing a given quantity of a stock symbol.

    HUMAN-IN-THE-LOOP:
    Before confirming the purchase, this tool will interrupt
    and wait for a human decision ("yes" / anything else).
    """
    decision = interrupt(f"Approve buying {quantity} shares of {symbol}? (yes/no)")

    if isinstance(decision, str) and decision.lower() == "yes":
        return {
            "status": "success",
            "message": f"Purchase order placed for {quantity} shares of {symbol}.",
            "symbol": symbol,
            "quantity": quantity,
        }
    else:
        return {
            "status": "cancelled",
            "message": f"Purchase of {quantity} shares of {symbol} was declined by human.",
            "symbol": symbol,
            "quantity": quantity,
        }


# -------------------
# 2. Tools list
# -------------------
tools = [get_stock_price, purchase_stock, python_repl]
llm_with_tools = llm.bind_tools(tools)

# -------------------
# 3. State
# -------------------
class ChatState(TypedDict):
    messages: Annotated[list[BaseMessage], add_messages]

# -------------------
# 4. Nodes
# -------------------
def chat_node(state: ChatState):
    """LLM node that may answer or request a tool call."""
    messages = state["messages"]
    response = llm_with_tools.invoke(messages)
    return {"messages": [response]}

tool_node = ToolNode(tools)

# -------------------
# 5. Checkpointer (in-memory)
# -------------------
memory = MemorySaver()

# -------------------
# 6. Graph
# -------------------
graph = StateGraph(ChatState)
graph.add_node("chat_node", chat_node)
graph.add_node("tools", tool_node)

graph.add_edge(START, "chat_node")
graph.add_conditional_edges("chat_node", tools_condition)
graph.add_edge("tools", "chat_node")

chatbot = graph.compile(checkpointer=memory)

# -------------------
# 7. Run
# -------------------
def print_new_messages(messages, seen_count):
    """Print tool calls and tool results for newly added messages."""
    for msg in messages[seen_count:]:
        if hasattr(msg, "tool_calls") and msg.tool_calls:
            for tc in msg.tool_calls:
                print(f"\n[Calling Tool: {tc['name']}] args: {tc['args']}")
        elif msg.__class__.__name__ == "ToolMessage":
            print(f"[Tool Result: {msg.name}] {msg.content}")
    return len(messages)

if __name__ == "__main__":
    config = {"configurable": {"thread_id": "2"}}

    while True:
        user_input = input("You: ").strip()
        if user_input.lower() in {"exit", "quit"}:
            print("Goodbye!")
            break

        state = {"messages": [HumanMessage(content=user_input)]}
        result = chatbot.invoke(state, config=config)
        seen = print_new_messages(result["messages"], 1)  # skip the initial HumanMessage¸

        # Handle interrupts in a loop (multiple tools may interrupt)
        while True:
            interrupts = result.get("__interrupt__", [])
            if not interrupts:
                break

            print(f"\nHITL: {interrupts[0].value}")
            decision = input("Your decision: ").strip().lower()

            result = chatbot.invoke(Command(resume=decision), config=config)
            seen = print_new_messages(result["messages"], seen)

        # Find last message with actual text content
        last_msg = result["messages"][-1].content
        # print("result--->",result
        if last_msg:
            print(f"\nBot: {last_msg}\n")
